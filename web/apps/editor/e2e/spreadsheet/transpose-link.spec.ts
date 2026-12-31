import {expect,test,type Page} from "@playwright/test";
import {book,cell,select,sheetId,value,root} from "./range-fixture.js";

const fx=(r:number,c:number,formula:string)=>({...value(r,c,null),formula});
const bold=(row:number,column:number)=>({type:"setCellStyle",sheetId,row,column,style:{font:{bold:true}}});
const dialog=(page:Page)=>page.getByRole("dialog",{name:"选择性粘贴"});
const button=(page:Page,name:string)=>page.getByRole("button",{name,exact:true});
async function copy(page:Page,r:number,c:number,endR:number,endC:number){
  await page.evaluate(()=>navigator.clipboard.writeText("准备复制"));
  await select(page,r,c,endR,endC);
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).not.toBe("准备复制");
}
async function transpose(page:Page,kind:string,link=false) {
  await page.keyboard.press("Control+Alt+v");
  const modal=dialog(page);
  await modal.getByRole("radio",{name:kind,exact:true}).check();
  await modal.getByLabel("转置行列").check();
  await expect(modal.getByRole("radio",{name:"含源列宽"})).toBeDisabled();
  await modal.getByRole("button",{name:link?"粘贴链接":"确定",exact:true}).click();
}
async function link(page:Page){
  await button(page,"选择性粘贴").click();
  await page.getByRole("menuitem",{name:"粘贴链接",exact:true}).click();
}
test.beforeEach(async({context,baseURL})=>context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL}));

const matrix=[value(0,0,1),fx(0,1,"=A1+$C$1"),value(0,2,2),
  value(1,0,10),fx(1,1,"=A2+$C$1"),fx(1,2,"=A2+1"),bold(0,1)];
test("矩形转置按原地址平移混合公式，保留源格式、复制结果和撤销",async({page,request})=>{
  const at=await book(page,request,[...matrix,value(4,3,20),value(5,3,30)]);
  await copy(page,0,0,1,2);
  await cell(page,3,4).click();
  await transpose(page,"全部");
  const got=await at(3);
  expect([got(3,4),got(3,5),got(4,4),got(4,5),got(5,4),got(5,5)])
    .toEqual([1,10,"=D5+$C$1","=E5+$C$1",2,"=D6+1"]);
  await expect(cell(page,4,4)).toHaveCSS("font-weight","700");
  await expect(cell(page,4,5)).toHaveText("24");
  await expect(cell(page,5,5)).toHaveText("31");
  await button(page,"撤销").click();
  expect((await at(4))(4,4)).toBeUndefined();
  await cell(page,3,4).click();
  await transpose(page,"数值和格式");
  expect((await at(5))(4,4)).toBe(3);
  await expect(cell(page,4,4)).toHaveCSS("font-weight","700");
});

test("跨文件转置公式和常量保留目标样式，格式单贴保留目标公式，不能从外部粘贴链接",async({page,request})=>{
  await book(page,request,matrix);
  await copy(page,0,0,1,2);
  const at=await book(page,request,[value(0,2,5),value(4,3,30),bold(4,5)]);
  await cell(page,3,4).click();
  await button(page,"选择性粘贴").click();
  await expect(page.getByRole("menuitem",{name:"粘贴链接",exact:true})).toBeDisabled();
  await page.keyboard.press("Escape");
  await cell(page,3,4).click();
  await transpose(page,"公式和常量");
  expect((await at(3))(4,4)).toBe("=D5+$C$1");
  await expect(cell(page,4,4)).not.toHaveCSS("font-weight","700");
  await expect(cell(page,4,5)).toHaveCSS("font-weight","700");
  await expect(cell(page,4,5)).toHaveText("40");
  await cell(page,3,4).click({button:"right"});
  await page.getByRole("menuitem",{name:"选择性粘贴…",exact:true}).click();
  await dialog(page).getByRole("radio",{name:"格式",exact:true}).check();
  await dialog(page).getByLabel("转置行列").check();
  await dialog(page).getByRole("button",{name:"确定"}).click();
  expect((await at(4))(4,4)).toBe("=D5+$C$1");
  await expect(cell(page,4,4)).toHaveCSS("font-weight","700");
  await expect(cell(page,4,5)).not.toHaveCSS("font-weight","700");
});

test("跨表转置链接正确转义表名，原表改动后刷新并重算",async({page,request},info)=>{
  const at=await book(page,request,[
    value(0,0,"部门"),value(0,1,"一月"),value(0,2,"二月"),value(0,3,"合计"),
    value(1,0,"研发"),fx(1,3,"=SUM(B2:C2)"),bold(1,1),
    {type:"createSheet",id:"detail",name:"O'Brien 华东"},
    {...value(0,0,120),sheetId:"detail"},{...value(1,0,80),sheetId:"detail"}
  ],"各部门预算");
  const tabs=page.locator(".ss__sheet-tab");
  await tabs.last().click();
  await copy(page,0,0,1,0);
  await tabs.first().click();
  await cell(page,1,1).click();
  await transpose(page,"全部",true);
  const got=await at(3);
  expect([got(1,1),got(1,2)]).toEqual(["='O''Brien 华东'!$A$1","='O''Brien 华东'!$A$2"]);
  await expect(cell(page,1,1)).toHaveCSS("font-weight","700");
  await expect(cell(page,1,3)).toHaveText("200");
  await tabs.last().click();
  await cell(page,0,0).click();
  await page.keyboard.type("145");
  await page.keyboard.press("Enter");
  await at(4);
  await page.reload();
  await tabs.first().click();
  await expect(cell(page,1,3)).toHaveText("225");
  await cell(page,1,1).click();
  await expect(page.locator(".ss__formula-input")).toHaveValue("='O''Brien 华东'!$A$1");
  await page.screenshot({path:info.outputPath("linked-summary.png"),animations:"disabled"});
  const id=new URL(page.url()).searchParams.get("doc")!;
  const response=await request.get(root(id)+"/export/xlsx");
  expect(response.ok()).toBeTruthy();
  await (await import("node:fs/promises")).writeFile(info.outputPath("linked-summary.xlsx"),await response.body());
});

test("重复链接使用绝对地址，拒绝源目标重叠和已被替换的剪贴板",async({page,request})=>{
  const at=await book(page,request,[value(0,0,4),value(0,1,9)]);
  await copy(page,0,0,0,1);
  await cell(page,0,1).click();
  await link(page);
  await expect(page.getByText(/链接目标与源区域重叠/).first()).toBeVisible();
  await select(page,2,2,3,5);
  await link(page);
  const got=await at(3);
  expect([got(2,2),got(2,3),got(3,4),got(3,5)]).toEqual(["=$A$1","=$B$1","=$A$1","=$B$1"]);
  await page.evaluate(()=>navigator.clipboard.writeText("外部替换"));
  await cell(page,6,0).click();
  await link(page);
  await expect(page.getByText(/剪贴板内容已变化/).first()).toBeVisible();
  expect((await at(3))(6,0)).toBeUndefined();
});
