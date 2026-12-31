import {expect,test,type Page,type APIRequestContext} from "@playwright/test";
import {book,cell,root,select,sheetId,value} from "./range-fixture.js";

const format=(row:number,column:number,color:string)=>({type:"setCellStyle",sheetId,row,column,
  style:{fill:{background:color},font:{bold:true}}});
const layout=(column:number,width:number)=>({type:"setColumnLayout",sheetId,columns:[{column,width}]});
const seed=[value(0,0,7),{...value(0,1,null),formula:"=A1*2"},format(0,1,"#bcd4ff"),layout(0,152),layout(1,124)];
const menu=(page:Page)=>page.getByRole("button",{name:"选择性粘贴",exact:true});
async function paste(page:Page,name:string) {
  await menu(page).click();
  await page.getByRole("menuitem",{name,exact:true}).click();
}
async function snapshot(page:Page,request:APIRequestContext) {
  const id=new URL(page.url()).searchParams.get("doc")!;
  const data=(await (await request.get(root(id)+"/snapshot")).json()).artifact.payload.data.sheets[0];
  return {at:(r:number,c:number)=>data.cells.find((x:{row:number;column:number})=>x.row===r && x.column===c),layout:data.metadata.columnLayout};
}
async function copy(page:Page) {
  await select(page,0,0,0,1);
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("7\t=A1*2");
  await expect.poll(()=>page.evaluate(async()=> (await navigator.clipboard.read())[0].types)).toContain("text/html");
}
async function system(page:Page,html:string,text:string) {
  await page.evaluate(async({html,text})=>navigator.clipboard.write([new ClipboardItem({
    "text/plain":new Blob([text],{type:"text/plain"}),"text/html":new Blob([html],{type:"text/html"}),
  })]),{html,text});
}
test.beforeEach(async({context,baseURL})=>context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL}));

test("跨工作簿带列宽粘贴，公式平移、格式、单步撤销及重做",async({page,request},info)=>{
  await book(page,request,seed);
  await copy(page);
  const at=await book(page,request,[value(2,2,"原内容"),layout(2,88)],"研发预算汇总");
  await cell(page,2,2).click();
  await menu(page).click();
  await expect(page.getByRole("menuitem",{name:"保留源列宽粘贴"})).toBeEnabled();
  await page.screenshot({path:info.outputPath("paste-menu.png"),animations:"disabled"});
  await page.getByRole("menuitem",{name:"保留源列宽粘贴"}).click();
  expect((await at(3))(2,3)).toBe("=C3*2");
  const saved=await snapshot(page,request);
  expect(saved.at(2,3).style).toMatchObject({fill:{background:"#bcd4ff"},font:{bold:true}});
  expect(saved.layout).toMatchObject([{column:2,width:152},{column:3,width:124}]);
  await expect(cell(page,2,3)).toHaveText("14");
  await page.screenshot({path:info.outputPath("paste-result.png"),animations:"disabled"});
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(2,2)).toBe("原内容");
  expect((await snapshot(page,request)).layout).toMatchObject([{column:2,width:88}]);
  await page.keyboard.press("Control+y");
  expect((await at(5))(2,3)).toBe("=C3*2");
  await page.reload();
  await cell(page,4,0).click();
  await page.keyboard.press("Control+Shift+v");
  expect((await at(6))(4,1)).toBe(14);
  expect((await snapshot(page,request)).at(4,1).style).toBeNull();
});

test("选择性粘贴区分公式、计算值加格式、仅列宽和同文本新复制",async({page,request})=>{
  const at=await book(page,request,[...seed,format(2,3,"#ffffcc"),value(2,3,3),value(6,2,"不变")]);
  await copy(page);
  await cell(page,2,2).click();
  await paste(page,"仅粘贴公式");
  expect((await at(3))(2,3)).toBe("=C3*2");
  expect((await snapshot(page,request)).at(2,3).style.fill.background).toBe("#ffffcc");
  await cell(page,4,2).click();
  await paste(page,"粘贴数值和格式");
  expect((await at(4))(4,3)).toBe(14);
  expect((await snapshot(page,request)).at(4,3).style.fill.background).toBe("#bcd4ff");
  await cell(page,6,2).click();
  await paste(page,"仅粘贴列宽");
  expect((await at(5))(6,2)).toBe("不变");
  expect((await snapshot(page,request)).layout.slice(-2)).toMatchObject([{column:2,width:152},{column:3,width:124}]);
  await page.evaluate(()=>navigator.clipboard.writeText("7\t=A1*2"));
  await cell(page,8,2).click();
  await page.keyboard.press("Control+v");
  expect((await at(6))(8,3)).toBe("=A1*2");
  expect((await snapshot(page,request)).at(8,3).style).toBeNull();
});

test("外部表格保留列宽、边框、前导零和换行，忽略隐藏公式，格式可单独应用",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"预算"),value(4,1,"原有")]);
  await system(page,'<table><colgroup><col style="width:120pt"><col width="128"></colgroup>'+
    '<tr><td style="background-color:#aaaaee;font-weight:bold;border-bottom:2px solid #336699">00123</td>'+
    '<td data-sheets-formula="=B1*4" style="text-align:right">42</td></tr><tr><td colspan="2">研发<br>中心</td></tr></table>',"00123\t42\n研发中心");
  await cell(page,1,0).click();
  await paste(page,"保留源列宽粘贴");
  const result=await at(3);
  expect([result(1,0),result(1,1),result(2,0)]).toEqual(["00123",42,"研发\n中心"]);
  const saved=await snapshot(page,request);
  expect(saved.at(1,0).style).toMatchObject({font:{bold:true},fill:{background:"#aaaaee"},borders:{bottom:{style:"medium",color:"#336699"}}});
  expect(saved.layout).toMatchObject([{column:0,width:160},{column:1,width:128}]);
  await cell(page,4,1).click();
  await paste(page,"仅粘贴格式");
  expect((await at(4))(4,1)).toBe("原有");
  expect((await snapshot(page,request)).at(4,1).style.fill.background).toBe("#aaaaee");
});

test("没有列宽时拒绝整个操作，保留原内容",async({page,request})=>{
  await book(page,request,[value(0,0,41)]);
  await page.evaluate(()=>navigator.clipboard.writeText("123"));
  await paste(page,"保留源列宽粘贴");
  await expect(page.getByText(/剪贴板缺少完整列宽/).first()).toBeVisible();
  expect((await snapshot(page,request)).at(0,0).value).toBe(41);
});

// LibreOffice Calc export of the column-layout XLSX fixture, with two hidden columns.
test("Calc 列组宽度与可见结果可跨应用粘贴",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"汇总")]);
  await system(page,`<table cellspacing="0" border="0">
  <colgroup width="155"></colgroup>
  <colgroup width="64"></colgroup>
  <tr>
    <td height="17" align="left" data-sheets-value="{ &quot;1&quot;: 2, &quot;2&quot;: &quot;部门&quot;}">部门</td>
    <td align="left" data-sheets-value="{ &quot;1&quot;: 2, &quot;2&quot;: &quot;季度小计&quot;}">季度小计</td>
  </tr>
  <tr>
    <td height="17" align="left" data-sheets-value="{ &quot;1&quot;: 2, &quot;2&quot;: &quot;研发&quot;}">研发</td>
    <td align="right" sdval="73" sdnum="2052;" data-sheets-formula="=SUM(RC[-2]:RC[-1])"><font face="Liberation Sans">73</font></td>
  </tr></table>`,"部门\t季度小计\n研发\t73");
  await cell(page,1,0).click();
  await paste(page,"保留源列宽粘贴");
  expect((await at(3))(2,1)).toBe(73);
  const saved=await snapshot(page,request);
  expect(saved.at(2,0).value).toBe("研发");
  expect(saved.layout).toMatchObject([{column:0,width:155},{column:1,width:64}]);
});
