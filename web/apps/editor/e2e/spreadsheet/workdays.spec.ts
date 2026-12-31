import { writeFile } from "node:fs/promises";
import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const api = "http://127.0.0.1:8788/api/artifacts/";

async function format(page:Page,code:string,commit:(apply:()=>Promise<void>)=>Promise<unknown>) {
  await page.keyboard.press("Control+1");
  const d=page.getByRole("dialog",{name:"设置单元格格式"});
  await d.getByLabel("数字格式").selectOption("日期和时间");
  await d.getByLabel("日期时间格式").selectOption(code);
  await commit(()=>d.getByRole("button",{name:"确定"}).click());
}

test("工作日公式格内补全与拖选节假日，按自定义周末排班，修改及撤销后 Excel 回读仍会重算",async({page,sheet,request},info)=>{
  const {cell,write,commit,select}=sheet;
  await select(0,0,1,1);
  await format(page,"yyyy/mm/dd",commit);
  await write("2024-01-01");
  await write("2024-01-07",1);
  await write("2024-01-02",0,1);
  await write("2024年1月4日",1,1);
  await expect(cell(1,1)).toHaveText("2024/01/04");
  await cell(0,2).click();
  await page.keyboard.type("=WORKDAY.I");
  const editor = page.locator("input.ss-grid__editor");
  await expect(page.getByRole("option",{name:/WORKDAY\.INTL/})).toBeVisible();
  await editor.press("Tab");
  await expect(editor).toHaveValue("=WORKDAY.INTL(");
  await cell().click();
  await page.keyboard.insertText(',3,"0000001",');
  await select(0,1,1,1);
  await expect(editor).toHaveValue('=WORKDAY.INTL(A1,3,"0000001",B1:B2');
  await commit(()=>editor.press("Enter"));
  await cell(0,2).click();
  await format(page,"yyyy-mm-dd",commit);
  await write("=NETWORKDAYS(A1,A2,B1:B2)",1,2);
  await write('=NETWORKDAYS.INTL(A1,A2,"0000001",B1:B2)',2,2);
  await write("=WORKDAY(A1,3,B1:B2)",3,2);
  await write("=ISOWEEKNUM(DATE(2021,1,1))",4,2);
  await write("=WEEKNUM(DATE(2021,1,3))",5,2);
  await write("=DAYS(A2,A1)",6,2);
  const verify = async (duplicate=false)=>{
    const values=duplicate ? ["2024-01-05","4","5","45296","53","2","6"] : ["2024-01-06","3","4","45299","53","2","6"];
    for (const [i,value] of values.entries()) await expect(cell(i,2)).toHaveText(value);
  };
  await verify();
  await write("2024-01-02",1,1);
  await verify(true);
  await sheet.click("撤销");
  await verify();
  await page.reload();
  await verify();
  await cell(0,2).click();
  await page.screenshot({path:info.outputPath("workdays.png")});
  const response=await request.get(api+sheet.id+"/export/xlsx");
  expect(response.ok()).toBeTruthy();
  const buffer=await response.body();
  await writeFile(info.outputPath("calendar.xlsx"),buffer);
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"排班.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer,
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await verify();
    await cell(4,2).click();
    await expect(page.getByRole("textbox",{name:"公式栏",exact:true})).toHaveValue("=ISOWEEKNUM(DATE(2021,1,1))");
    await cell(1,1).dblclick();
    await editor.fill("2024-01-02");
    await editor.press("Enter");
    await verify(true);
  } finally {await request.delete(api+id);}
});

test("累计时长和日期时间保留数值及编辑精度，工时可以参与计算",async({page,sheet})=>{
  const {cell,write,commit}=sheet;
  await cell().click();
  await format(page,"[h]:mm:ss",commit);
  await write("36:00");
  await expect(cell()).toHaveText("36:00:00");
  await write("=A1*24",0,1);
  await expect(cell(0,1)).toHaveText("36");
  await cell(1).click();
  await format(page,"yyyy-mm-dd hh:mm:ss",commit);
  await write("2024/2/29 6:00 PM",1);
  await expect(cell(1)).toHaveText("2024-02-29 18:00:00");
  await write("=HOUR(A2)",1,1);
  await expect(cell(1,1)).toHaveText("18");
  await cell(2).click();
  await format(page,"hh:mm",commit);
  await write("01:02:12",2);
  await expect(cell(2)).toHaveText("01:02");
  await cell(2).dblclick();
  const editor=page.locator("input.ss-grid__editor");
  await expect(editor).toHaveValue("01:02:12");
  await editor.press("Escape");
  const snapshot=await sheet.read();
  expect(snapshot.sheet.cells.find(c=>c.row===0&&c.column===0)?.value).toBe(1.5);
  expect(snapshot.sheet.cells.find(c=>c.row===1&&c.column===0)?.value).toBe(45351.75);
  await page.reload();
  await expect(cell(0,1)).toHaveText("36");
  await expect(cell(1,1)).toHaveText("18");
});

test("1904 工作簿忽略旧缓存，工作日、首周和闰日在重新导出后保持一致",async({page,sheet,request})=>{
  const {unzipSync,zipSync,strToU8,strFromU8}=await import("fflate");
  const formulas=[
    "=WORKDAY(0,1,3)", "=NETWORKDAYS.INTL(0,6,,3)", "=WEEKDAY(0,2)",
    "=ISOWEEKNUM(0)", '=DATEVALUE("1904-02-29")', "=WEEKNUM(0,21)",
  ];
  for (const [row,formula] of formulas.entries()) await sheet.write(formula,row);
  const download=async(id:string) => {
    const response=await request.get(api+id+"/export/xlsx");
    expect(response.ok()).toBeTruthy();
    return unzipSync(await response.body());
  };
  const files=await download(sheet.id);
  const book="xl/workbook.xml",tab="xl/worksheets/sheet1.xml";
  files[book]=strToU8(strFromU8(files[book]).replace("<bookViews>",'<workbookPr date1904="1"/><bookViews>'));
  const xml=strFromU8(files[tab]);
  expect(xml).toContain("_xlfn.ISOWEEKNUM(0)");
  files[tab]=strToU8(xml.replace("NETWORKDAYS.INTL(","_xlfn.NETWORKDAYS.INTL("));
  const response=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"日期系统.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer:Buffer.from(zipSync(files)),
  }}});
  expect(response.ok(),await response.text()).toBeTruthy();
  const {id}=await response.json();
  try {
    await page.goto("/?doc="+id);
    const expected=[4,4,5,53,59,53];
    for (const [row,value] of expected.entries()) await expect(sheet.cell(row)).toHaveText(String(value));
    const saved=await download(id);
    expect(strFromU8(saved[book])).toContain('date1904="1"');
    const cells = strFromU8(saved[tab]);
    expect(cells).not.toContain("_xlfn._xlfn.");
    expect(Array.from(cells.matchAll(/<v>([^<]+)<\/v>/g),m=>Number(m[1]))).toEqual(expected);
  } finally {await request.delete(api+id);}
});

test("按名单填写工期只能选择本行假期，撤权后清除日期和结果",async({browser,sheet,request})=>{
  const url=api+sheet.id;
  await sheet.write("45292");
  await sheet.write("45293",0,1);
  await sheet.write("45294",1,1);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign=async (allowed:boolean) => {
    const {revision}=await sheet.read();
    const result=await request.patch(url+"/spreadsheet-protections",{data:{
      expectedVersion:allowed?0:1,expectedRevision:revision,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true,
      assignments:allowed?[{row:0,userId:"writer"}]:[],
    }});
    expect(result.ok(),await result.text()).toBeTruthy();
  };
  await assign(true);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    const target=peer.locator('[data-cell="0:2"]');
    const input=peer.locator("input.ss-grid__editor");
    await expect(peer.locator('[data-cell="1:1"]')).toHaveAttribute("data-access","hidden");
    await target.dblclick();
    await input.fill("=WORKDAY.INTL(A1,1,,B1)");
    await input.press("Enter");
    await expect(target).toHaveText("45294");
    await expect.poll(async()=>(await sheet.read()).revision).toBe(5);
    await target.dblclick();
    await input.fill("=WORKDAY.INTL(A1,1,,B1:B2)");
    await input.press("Enter");
    await expect(peer.getByText(/整行隐私只支持本行公式/)).toBeVisible();
    await input.press("Escape");
    expect((await sheet.read()).revision).toBe(5);
    await assign(false);
    await expect(target).toHaveAttribute("data-access","hidden");
    await expect(target).toHaveText("");
    await expect(peer.locator('[data-cell="0:0"]')).toHaveText("");
  } finally {await peer.close();}
});
