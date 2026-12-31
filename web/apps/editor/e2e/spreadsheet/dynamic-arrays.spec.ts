import { writeFile } from "node:fs/promises";
import { expect } from "@playwright/test";
import { unzipSync, strFromU8 } from "fflate";
import { test } from "./ribbon-fixture.js";
import { readXlsxSheets } from "../support/workbookExport.js";

const api = "http://127.0.0.1:8788/api/artifacts/";

test("直接输入公式并拖选，多条件筛选名单并按积分排序，序号随结果伸缩", async ({sheet, page, context, baseURL}, info) => {
  const {write, cell, select, commit} = sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"], {origin:baseURL});
  await cell().click();
  const sample = [
    "工号\t姓名\t部门\t积分\t\t序号\t工号\t姓名\t部门\t积分",
    "101\t陈琪\t研发\t82", "102\t吴桐\t财务\t95", "103\t王宁\t研发\t99",
    "104\t周舟\t研发\t76", "105\t沈晨\t研发\t88", "", "最低积分\t80",
  ].join("\n");
  await page.evaluate(t=>navigator.clipboard.writeText(t), sample);
  await commit(()=>page.keyboard.press("Control+v"));
  await cell(1,6).click();
  await page.keyboard.type("=SORT(FILTER(");
  await select(1,0,5,3);
  await page.keyboard.insertText(",(");
  await select(1,2,5,2);
  await page.keyboard.insertText('="研发")*(');
  await select(1,3,5,3);
  await page.keyboard.insertText(">=");
  await cell(7,1).click();
  const input = page.locator("input.ss-grid__editor");
  await expect(input).toHaveValue('=SORT(FILTER(A2:D6,(C2:C6="研发")*(D2:D6>=B8');
  await page.keyboard.insertText(")),4,-1)");
  await commit(()=>input.press("Enter"));
  await write("=SEQUENCE(ROWS(G2#))",1,5);
  await write("部门列表",7,5);
  await write("=UNIQUE(C2:C6)",8,5);
  await expect(cell(9,5)).toHaveText("财务");
  for (const [i,name] of ["王宁","沈晨","陈琪"].entries()) {
    await expect(cell(i+1,7)).toHaveText(name);
    await expect(cell(i+1,5)).toHaveText(String(i+1));
  }
  await cell(3,9).dblclick();
  await expect(input).toHaveCount(0);
  await expect(page.getByText("展开结果 · 请编辑 G2")).toBeVisible();
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("82");
  await cell(1,6).click();
  await page.screenshot({path:info.outputPath("dynamic-arrays.png")});
  await write("98",7,1);
  await expect(cell(1,7)).toHaveText("王宁");
  await expect(cell(2,5)).toHaveText("");
  await expect(cell(3,9)).toHaveText("");
  await write("101",7,1);
  await expect(cell(1,6)).toHaveText("#CALC!");
  await sheet.click("撤销");
  await expect(cell(1,7)).toHaveText("王宁");
  await write("占用",2,9);
  await write("75",7,1);
  await expect(cell(1,6)).toHaveText("#SPILL!");
  await expect(cell(2,9)).toHaveText("占用");
  await cell(2,9).click();
  await commit(()=>page.keyboard.press("Delete"));
  await page.reload();
  await expect(cell(4,5)).toHaveText("4");
  await expect(cell(4,7)).toHaveText("周舟");
});

test("六种动态数组写入 XLSX，严格导入后修改源表重新计算", async ({sheet,page,context,request,baseURL},info)=>{
  const {write,cell,commit}=sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(()=>navigator.clipboard.writeText("1\t30\t2\n2\t10\t1\n3\t30\t1\n4\t20\t2"));
  await commit(()=>page.keyboard.press("Control+v"));
  await write("=SORT(FILTER(A1:B4,C1:C4=1),2,-1)",0,4);
  await write("=SORT(UNIQUE(B1:B4))",3,4);
  await write("=SORTBY(A1:A4,C1:C4,1,B1:B4,-1)",7,4);
  await write("=SEQUENCE(2,3,11,-2)",0,6);
  await write("=TRANSPOSE(A1:B3)",3,6);
  await write("=SUM(FILTER(B1:B4,C1:C4=1))",6,6);
  await write("=FILTER(A1:A4,B1:B4>100,99)",7,6);
  const check = async () => {
    for (const [row,col,value] of [[0,4,3],[1,5,10],[5,4,30],[7,4,3],[10,4,4],[1,8,1],[4,7,10],[6,6,40],[7,6,99]]) {
      await expect(cell(row,col)).toHaveText(String(value));
    }
  };
  await check();
  const file=api+sheet.id+"/export/xlsx";
  const [flat]=await readXlsxSheets(request,await (await request.get(file+"?valuesOnly=true")).body());
  expect(flat.cells.every(c=>!c.formula)).toBe(true);
  expect(flat.cells.find(c=>c.row===1 && c.column===5)?.value).toBe(10);
  const buffer=await (await request.get(file)).body();
  await writeFile(info.outputPath("dynamic-arrays.xlsx"),buffer);
  const xml=strFromU8(unzipSync(buffer)["xl/worksheets/sheet1.xml"]);
  expect(xml).toContain('<f t="array" ref="E1:F2">_xlfn._xlws.SORT(_xlfn._xlws.FILTER(');
  for(const name of ["_xlfn.UNIQUE","_xlfn.SEQUENCE","_xlfn.SORTBY","TRANSPOSE"]) expect(xml).toContain(name+"(");
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"动态名单.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer,
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await check();
    await cell(1,1).dblclick();
    const input=page.locator("input.ss-grid__editor");
    await input.fill("30");
    await input.press("Enter");
    await expect(cell(6,6)).toHaveText("60");
    await expect(page.locator(".ss__status")).toContainText("已同步");
    await page.reload();
    await expect(cell(5,4)).toHaveText("");
    await expect(cell(4,7)).toHaveText("30");
    await expect(cell(7,4)).toHaveText("2");
  } finally {await request.delete(api+id);}
});

test("IFERROR 包住 FILTER，逐格替换错误或显示无记录，导出重开后仍可还原名单", async ({sheet, request, page})=>{
  const {cell,write} = sheet;
  await write("甲");
  await write("=1/0",0,1);
  await write("乙",1,0);
  await write("=NA()",1,1);
  await write('=IFERROR(FILTER(A1:B2,A1:A2<>""),"暂缺")',0,3);
  await write('=IFNA(FILTER(A1:B2,A1:A2<>""),"未登记")',3,3);
  await write('=IFERROR(FILTER(A1:B2,A1:A2="丙"),"无记录")',6,3);
  const check = async () => {
    await expect(cell(0,3)).toHaveText("甲");
    await expect(cell(1,3)).toHaveText("乙");
    await expect(cell(0,4)).toHaveText("暂缺");
    await expect(cell(1,4)).toHaveText("暂缺");
    await expect(cell(3,4)).toHaveText("#DIV/0!");
    await expect(cell(4,4)).toHaveText("未登记");
    await expect(cell(6,3)).toHaveText("无记录");
    await expect(cell(6,4)).toHaveText("");
  };
  await check();
  const buffer=await (await request.get(api+sheet.id+"/export/xlsx")).body();
  const xml=strFromU8(unzipSync(buffer)["xl/worksheets/sheet1.xml"]);
  expect(xml).toContain('<f t="array" ref="D1:E2">IFERROR(_xlfn._xlws.FILTER(');
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"无记录.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer,
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await check();
    await cell(1,0).dblclick();
    const input=page.locator("input.ss-grid__editor");
    await input.fill("丙");
    await input.press("Enter");
    await expect(cell(6,3)).toHaveText("丙");
    await expect(cell(6,4)).toHaveText("无记录");
    await expect(page.locator(".ss__status")).toContainText("已同步");
  } finally {await request.delete(api+id);}
});
