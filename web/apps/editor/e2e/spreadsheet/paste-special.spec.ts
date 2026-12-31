import { expect, test, type Page } from "@playwright/test";
import { book, cell, root, save, select, sheetId, value } from "./range-fixture.js";

const text=(page:Page,s:string)=>page.evaluate(s=>navigator.clipboard.writeText(s),s);
const fx=(r:number,c:number,formula:string)=>({...value(r,c,null),formula});
const dialog=(page:Page)=>page.getByRole("dialog",{name:"选择性粘贴"});
const button=(page:Page,name:string)=>page.getByRole("button",{name,exact:true});
const apply=(page:Page)=>dialog(page).getByRole("button",{name:"确定"}).click();
const radio=(page:Page,name:string)=>dialog(page).getByRole("radio",{name,exact:true});
async function special(page:Page){
  await page.keyboard.press("Control+Alt+v");
  await expect(dialog(page)).toBeVisible();
}
test.beforeEach(async({context,baseURL})=>context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL}));

test("反向选区批量乘，保留公式和数据联动，一笔撤销和重做",async({page,request},info)=>{
  const at=await book(page,request,[value(0,0,"商品"),value(0,1,"单价"),value(0,2,"件数"),value(0,3,"金额"),
    value(1,0,"手账本"),value(1,1,20),value(1,2,3),fx(1,3,"=B2*C2"),
    value(2,0,"签字笔"),value(2,1,5),value(2,2,4),fx(2,3,"=B3*C3"),
    value(3,0,"便签纸"),value(3,3,25)],"办公用品预算");
  await text(page,"2");
  await select(page,3,3,1,3);
  await button(page,"选择性粘贴").click();
  await page.getByRole("menuitem",{name:"选择性粘贴…",exact:true}).click();
  await radio(page,"数值").check();
  await radio(page,"乘").check();
  await expect(dialog(page)).toContainText("D2:D4");
  await page.screenshot({path:info.outputPath("paste-special.png"),animations:"disabled"});
  await apply(page);
  const actual=await at(3);
  expect([actual(1,3),actual(2,3),actual(3,3)]).toEqual(["=(B2*C2)*2","=(B3*C3)*2",50]);
  await expect(cell(page,1,3)).toHaveText("120");
  await expect(cell(page,2,3)).toHaveText("40");
  await button(page,"撤销").click();
  expect((await at(4))(1,3)).toBe("=B2*C2");
  await button(page,"重做").click();
  expect((await at(5))(3,3)).toBe(50);
  await page.reload();
  await cell(page,1,1).click();
  await page.keyboard.type("30");
  await page.keyboard.press("Enter");
  await at(6);
  await expect(cell(page,1,3)).toHaveText("180");
});

test("重复二维区域，平移混合引用，保留零值，跳过空白和原格式",async({page,request})=>{
  const at=await book(page,request,[value(0,0,3),fx(0,1,"=A1+$A$1"),value(1,1,0),
    value(3,2,"保留"),fx(3,4,"=C3+1"),value(5,5,999),
    {type:"setCellStyle",sheetId,row:3,column:2,style:{font:{bold:true}}}]);
  await select(page,0,0,1,1);
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toContain("=A1+$A$1");
  await select(page,2,2,5,5);
  await special(page);
  await dialog(page).getByLabel("跳过空白单元格").check();
  await apply(page);
  const got=await at(3);
  expect([got(2,3),got(2,5),got(4,3),got(4,5)]).toEqual(["=C3+$A$1","=E3+$A$1","=C5+$A$1","=E5+$A$1"]);
  expect([got(3,2),got(3,4),got(3,5),got(5,5)]).toEqual(["保留","=C3+1",0,0]);
  await expect(cell(page,3,2)).toHaveCSS("font-weight","700");
  await button(page,"撤销").click();
  expect((await at(4))(5,5)).toBe(999);
});

test("普通粘贴重复到完整选区，非整数倍不覆盖，单个起点仍可自动铺开",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"原文")]);
  await text(page,"1\t2");
  await select(page,0,0,0,2);
  await page.keyboard.press("Control+v");
  await expect(page.getByText(/目标行列数须为复制区域的整数倍/).first()).toBeVisible();
  await expect(cell(page,0,0)).toHaveText("原文");
  await select(page,2,0,3,3);
  await page.keyboard.press("Control+v");
  const got=await at(3);
  expect([0,1,2,3].map(c=>got(3,c))).toEqual([1,2,1,2]);
  await cell(page,5,0).click();
  await page.keyboard.press("Control+v");
  expect((await at(4))(5,1)).toBe(2);
});

test("外部竖列转置后减去，空白保留，除零显示错误",async({page,request})=>{
  const at=await book(page,request,[value(0,0,18),value(0,1,20),value(0,2,50)]);
  await text(page,"3\n\n7");
  await special(page);
  await radio(page,"数值").check();
  await dialog(page).getByLabel("转置行列").check();
  await dialog(page).getByLabel("跳过空白单元格").check();
  await radio(page,"减").check();
  await apply(page);
  const got=await at(3);
  expect([got(0,0),got(0,1),got(0,2)]).toEqual([15,20,43]);
  await text(page,"5\t0");
  await cell(page,0,0).click();
  await special(page);
  await radio(page,"除").check();
  await apply(page);
  expect((await at(4))(0,0)).toBe(3);
  await expect(cell(page,0,1)).toHaveText("#DIV/0!");
});

test("窄屏取消不改内容，加入非数字时整批回退",async({page,request})=>{
  const at=await book(page,request,[value(0,0,40),value(1,0,"000018")]);
  await page.setViewportSize({width:390,height:558});
  await text(page,"10");
  await select(page,0,0,1,0);
  await special(page);
  await radio(page,"格式").check();
  await expect(radio(page,"加")).toBeDisabled();
  await page.keyboard.press("Escape");
  await expect(dialog(page)).toHaveCount(0);
  await special(page);
  await radio(page,"加").check();
  await apply(page);
  await expect(page.getByText(/非数值内容/).first()).toBeVisible();
  expect((await at(2))(0,0)).toBe(40);
  await page.reload();
  await expect(cell(page,1,0)).toHaveText("000018");
});

test("离线批量加数重开不重复运算，重新联网仅保存一次",async({page,context,request})=>{
  const at=await book(page,request,[value(0,0,11),value(1,0,17)]);
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell","ready");
  await context.setOffline(true);
  await text(page,"3");
  await select(page,0,0,1,0);
  await special(page);
  await radio(page,"加").check();
  await apply(page);
  await expect(cell(page,0,0)).toHaveText("14");
  await expect(cell(page,1,0)).toHaveText("20");
  await page.reload();
  await expect(cell(page,1,0)).toHaveText("20");
  expect((await at(2))(0,0)).toBe(11);
  await context.setOffline(false);
  const got=await at(3);
  expect([got(0,0),got(1,0)]).toEqual([14,20]);
  await page.reload();
  await expect(cell(page,0,0)).toHaveText("14");
  await expect(cell(page,1,0)).toHaveText("20");
});

test("运算对话框打开期间其他人修改数据，确认不覆盖新版本",async({page,request})=>{
  const at=await book(page,request,[value(0,0,10)]);
  await text(page,"5");
  await special(page);
  await radio(page,"加").check();
  const id=new URL(page.url()).searchParams.get("doc")!;
  await save(request,id,2,[value(0,0,70)]);
  await expect(cell(page,0,0)).toHaveText("70",{timeout:15000});
  await apply(page);
  await expect(page.getByText(/选区、内容或权限已变化/).first()).toBeVisible();
  expect((await at(3))(0,0)).toBe(70);
});

test("整片粘贴运算后导出 Excel，严格导入仍保留相对引用和重算",async({page,request},info)=>{
  const at=await book(page,request,[value(0,0,"数量"),value(0,1,"单价"),value(0,2,"金额"),
    value(1,0,4),value(1,1,25),fx(1,2,"=A2*B2"),
    value(2,0,9),value(2,1,10),fx(2,2,"=A3*B3"),
    value(3,0,"合计"),fx(3,2,"=SUM(C2:C3)")],"采购预算");
  await select(page,1,2,2,2);
  await text(page,"1.5");
  await special(page);
  await radio(page,"乘").check();
  await apply(page);
  await at(3);
  await expect(cell(page,3,2)).toHaveText("285");
  const id=new URL(page.url()).searchParams.get("doc")!;
  const exportFile=await request.get(root(id)+"/export/xlsx");
  expect(exportFile.ok()).toBeTruthy();
  const buffer=await exportFile.body();
  await (await import("node:fs/promises")).writeFile(info.outputPath("purchase-plan.xlsx"),buffer);
  const imported=await request.post("/api/artifacts/import",{multipart:{mode:"strict",file:{
    name:"采购预算.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer,
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const copy=await imported.json();
  try {
    expect(copy.warnings).toEqual([]);
    await page.goto("/?doc="+copy.id);
    await expect(cell(page,3,2)).toHaveText("285");
    await cell(page,1,0).click();
    await page.keyboard.type("6");
    await page.keyboard.press("Enter");
    await expect(cell(page,3,2)).toHaveText("360");
  } finally {await request.delete(root(copy.id));}
});
