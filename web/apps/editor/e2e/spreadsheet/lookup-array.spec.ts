import { writeFile } from "node:fs/promises";
import { expect } from "@playwright/test";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { test } from "./ribbon-fixture.js";
import { readXlsxSheets } from "../support/workbookExport.js";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const lookup = '=XLOOKUP(E2,A2:A4,B2:C4,"未登记",0,-1)';
const sample = "工号\t姓名\t部门\t\t查找工号\t姓名\t部门\n101\t小陈\t人事\t\t101\n102\t小吴\t财务\n101\t小陈\t研发";

test("按工号拖选多列，展开结果只读，复制、仅值粘贴、重算和撤销", async ({sheet, page, context, baseURL}, info) => {
  const {write, cell, commit, select} = sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(t=>navigator.clipboard.writeText(t), sample);
  await commit(()=>page.keyboard.press("Control+v"));
  await cell(1,5).click();
  await page.keyboard.type("=XLOOKUP(");
  await cell(1,4).click();
  await page.keyboard.insertText(",");
  await select(1,0,3,0);
  await page.keyboard.insertText(",");
  await select(1,1,3,2);
  const input = page.locator("input.ss-grid__editor");
  await expect(input).toHaveValue("=XLOOKUP(E2,A2:A4,B2:C4");
  await page.keyboard.insertText(',"未登记",0,-1)');
  await commit(()=>input.press("Enter"));
  await expect(cell(1,5)).toHaveText("小陈");
  await expect(cell(1,6)).toHaveText("研发");
  await cell(1,6).dblclick();
  await expect(input).toHaveCount(0);
  await expect(page.getByText("展开结果 · 请编辑 F2")).toBeVisible();
  const bar = page.getByRole("textbox",{name:"公式栏",exact:true});
  await expect(bar).toHaveValue(lookup);
  await expect(bar).toHaveAttribute("readonly","");
  await page.screenshot({path:info.outputPath("lookup-array.png")});
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("研发");
  await select(1,5,1,6);
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toContain("=XLOOKUP(");
  await cell(4,5).click({button:"right"});
  await commit(()=>page.getByRole("menuitem",{name:"仅粘贴数值",exact:true}).click());
  await expect(cell(4,5)).toHaveText("小陈");
  await expect(cell(4,6)).toHaveText("研发");
  await write("=G2",2,5);
  await write("102",1,4);
  await expect(cell(1,5)).toHaveText("小吴");
  await expect(cell(1,6)).toHaveText("财务");
  await expect(cell(2,5)).toHaveText("财务");
  await expect(cell(4,6)).toHaveText("研发");
  await write("103",1,4);
  await expect(cell(1,5)).toHaveText("未登记");
  await expect(cell(1,6)).toHaveText("");
  await sheet.click("撤销");
  await expect(cell(1,6)).toHaveText("财务");
  await page.reload();
  await expect(cell(1,6)).toHaveText("财务");
  expect((await sheet.read()).sheet.cells.find(c=>c.row===1 && c.column===6)).toBeUndefined();
});

test("多行展开保护已有值，清除障碍、F9 和 XLSX 往返", async({sheet, page, context, request, baseURL},info)=>{
  const {write,cell,commit}=sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(()=>navigator.clipboard.writeText("1\t2\t3\n10\t20\t30\n100\t200\t300"));
  await commit(()=>page.keyboard.press("Control+v"));
  await write("保留",1,4);
  await write("=XLOOKUP(2,A1:C1,A2:C3)",0,4);
  await expect(cell(0,4)).toHaveText("#SPILL!");
  await expect(cell(1,4)).toHaveText("保留");
  await cell(1,4).click();
  await commit(()=>page.keyboard.press("Delete"));
  await expect(cell(0,4)).toHaveText("20");
  await expect(cell(1,4)).toHaveText("200");
  await write("=SUM(E1:E2)",2,4);
  await expect(cell(2,4)).toHaveText("220");
  await write("=XLOOKUP(2,A1:A3,B1:C3,99)",3,4);
  await expect(cell(3,4)).toHaveText("99");
  await write("=XLOOKUP(10,A1:A3,B1:C3)",4,4);
  await expect(cell(4,5)).toHaveText("30");
  const file=api+sheet.id+"/export/";
  const tsv=await (await request.get(file+"tsv")).text();
  expect(tsv.trim().split(/\r?\n/).map(r=>r.split("\t").slice(4))).toEqual([["20",""],["200",""],["220",""],["99",""],["20","30"]]);
  const [flat]=await readXlsxSheets(request,await (await request.get(file+"xlsx?valuesOnly=true")).body());
  expect(flat.cells.every(c=>!c.formula)).toBe(true);
  expect(flat.cells.find(c=>c.row===1 && c.column===4)?.value).toBe(200);
  const buffer=await (await request.get(file+"xlsx")).body();
  await writeFile(info.outputPath("array.xlsx"),buffer);
  const files=unzipSync(buffer), tab="xl/worksheets/sheet1.xml", xml=strFromU8(files[tab]);
  expect(strFromU8(files["xl/metadata.xml"])).toContain("XLDAPR");
  expect(xml).toContain('<f t="array" ref="E1:E2">_xlfn.XLOOKUP(');
  expect(xml).toContain('<f t="array" ref="E5:F5">_xlfn.XLOOKUP(');
  expect(xml).toContain('<c r="E2"><v>200</v></c>');
  expect(xml).toContain('<c r="F5"><v>30</v></c>');
  const stale=xml.replace('<c r="E2"><v>200</v></c>','<c r="E2"><v>999</v></c>');
  expect(stale).not.toEqual(xml);
  files[tab]=strToU8(stale);
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"查找展开.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:Buffer.from(zipSync(files)),
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await expect(cell(1,4)).toHaveText("200");
    await expect(cell(2,4)).toHaveText("220");
    await expect(cell(4,5)).toHaveText("30");
  } finally {await request.delete(api+id);}
  await page.goto("/?doc="+sheet.id);
  await expect(cell(1,4)).toHaveText("200");
  await page.getByRole("tab",{name:"公式",exact:true}).click();
  await page.getByRole("toolbar",{name:"公式",exact:true}).getByRole("button",{name:"计算选项"}).click();
  await commit(()=>page.getByRole("menuitem",{name:"手动计算",exact:true}).click());
  await write("500",2,1);
  await expect(cell(1,4)).toHaveText("200");
  await page.keyboard.press("F9");
  await expect(cell(1,4)).toHaveText("500");
  await expect(cell(2,4)).toHaveText("520");
});

for (const [formula,row] of [["=XLOOKUP(2,A1:A2,B1:C2)",0],["=FILTER(B1:C2,A1:A2>0)",1]] as const)
test(formula+" 查看者的展开目标被隐藏后不返回任何一部分，所有者仍能计算",async({sheet,request,browser,page})=>{
  for (const [index,n] of [1,10,20,2,30,40].entries()) await sheet.write(String(n),Math.floor(index/3),index%3);
  await sheet.write(formula,0,4);
  const url=api+sheet.id;
  expect((await request.put(url+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBe(true);
  const viewer=await browser.newPage(sheetSession("reader"));
  try {
    await viewer.goto("/?doc="+sheet.id);
    const child=viewer.locator('[data-cell="'+row+':5"]');
    await expect(child).toHaveText("40");
    const res=await request.put(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:(await sheet.read()).revision,
      rules:[{sheetId:"sheet-1",range:{startRow:row,endRow:row,startColumn:5,endColumn:5},defaultAccess:"hidden",members:{}}]}});
    expect(res.ok(),await res.text()).toBeTruthy();
    await expect(child).toHaveAttribute("data-access","hidden");
    await expect(viewer.locator('[data-cell="0:4"]')).toHaveText("#SPILL!");
    await expect(sheet.cell(row,5)).toHaveText("40");
    const projected=await request.get(url+"/projection/spreadsheet?sheetId=sheet-1&startRow=0&endRow=2&startColumn=0&endColumn=7",{headers:sheetHeaders("reader")});
    const {data}=await projected.json();
    expect(data.values["0:5"]).toBeUndefined();
    expect(data.values["1:5"]).toBeUndefined();
    expect(data.values["1:4"]).toBeUndefined();
    expect(data.spillExtent).toBeUndefined();
    expect(data.values["0:4"].value.code).toBe("spill");
    for (const suffix of ["","?valuesOnly=true"]) {
      const file = await request.get(url+"/export/xlsx"+suffix,{headers:sheetHeaders("reader")});
      expect(file.ok()).toBeTruthy();
      const xml = strFromU8(unzipSync(await file.body())["xl/worksheets/sheet1.xml"]);
      for (const pos of ["F1","E2","F2"]) expect(xml).not.toContain('<c r="'+pos+'"');
      expect(xml).not.toMatch(/ref="E1:F[12]"/);
      expect(xml).not.toMatch(/<c r="E1"[^>]*><f[^>]*>[^<]*<\/f><v>/);
    }
  } finally {await viewer.close();}
});

test("展开操作符引用整个区域，跟随宽度、源数据和 XLSX 重开变化", async({sheet,page,request,context,baseURL},info)=>{
  const {write,cell,commit}=sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(()=>navigator.clipboard.writeText("1\t10\t20\t30\n2\t40\t50\t60"));
  await commit(()=>page.keyboard.press("Control+v"));
  await write("=XLOOKUP(2,A1:A2,B1:C2)",0,5);
  await write("=SUM(F1#)",1,5);
  await write("=$F$1#",3,5);
  await write("=COLUMNS(F4#)",4,5);
  await expect(cell(1,5)).toHaveText("90");
  await expect(cell(3,6)).toHaveText("50");
  await expect(cell(4,5)).toHaveText("2");
  await write("=XLOOKUP(2,A1:A2,B1:D2)",0,5);
  await expect(cell(1,5)).toHaveText("150");
  await expect(cell(3,7)).toHaveText("60");
  await expect(cell(4,5)).toHaveText("3");
  await write("21",1,3);
  await expect(cell(1,5)).toHaveText("111");
  await expect(cell(3,7)).toHaveText("21");
  const buffer=await (await request.get(api+sheet.id+"/export/xlsx")).body();
  await writeFile(info.outputPath("spill-reference.xlsx"),buffer);
  const valuesOnly=await (await request.get(api+sheet.id+"/export/xlsx?valuesOnly=true")).body();
  await writeFile(info.outputPath("spill-reference-values.xlsx"),valuesOnly);
  const [flat]=await readXlsxSheets(request,valuesOnly);
  expect(flat.cells.every(c=>!c.formula)).toBe(true);
  expect(flat.cells.filter(c=>c.column>=5).map(c=>c.value)).toEqual([40,50,21,111,40,50,21,3]);
  const xml=strFromU8(unzipSync(buffer)["xl/worksheets/sheet1.xml"]);
  expect(xml).toContain("SUM(_xlfn.ANCHORARRAY(F1))");
  expect(xml).toContain('<f t="array" ref="F4:H4">_xlfn.ANCHORARRAY($F$1)');
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"展开引用.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer,
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await expect(cell(3,7)).toHaveText("21");
    await expect(cell(1,5)).toHaveText("111");
    await expect(cell(4,5)).toHaveText("3");
    await cell(1,5).click();
    await expect(page.getByRole("textbox",{name:"公式栏",exact:true})).toHaveValue("=SUM(F1#)");
  } finally {await request.delete(api+id);}
});

test("Z1000 处展开到 AA 列和 1001 行，重开仍能访问，源格以外无持久化值",async({sheet,page,context,baseURL})=>{
  const {write,cell,commit}=sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(()=>navigator.clipboard.writeText("1\t10\t20\n2\t40\t50"));
  await commit(()=>page.keyboard.press("Control+v"));
  const edge=()=>page.locator(".ss-grid__viewport").evaluate(n=>n.scrollTo(n.scrollWidth,n.scrollHeight));
  await edge();
  await expect(cell(999,25)).toBeVisible();
  await write("=XLOOKUP(2,A1:A2,B1:C2)",999,25);
  await edge();
  await expect(cell(999,26)).toHaveText("50");
  await write("=XLOOKUP(10,B1:C1,B1:C2)",999,24);
  await edge();
  await expect(cell(1000,24)).toHaveText("40");
  expect((await sheet.read()).sheet.cells).toHaveLength(8);
  await page.reload();
  await expect(cell()).toBeVisible();
  await expect.poll(async()=>{
    await edge();
    return cell(1000,24).count();
  }).toBe(1);
  await expect(cell(999,26)).toHaveText("50");
  await expect(cell(1000,24)).toHaveText("40");
  await cell(999,26).click();
  await expect(page.getByText("展开结果 · 请编辑 Z1000")).toBeVisible();
});
