import { writeFile } from "node:fs/promises";
import { expect } from "@playwright/test";
import { unzipSync,zipSync,strFromU8,strToU8 } from "fflate";
import { test } from "./ribbon-fixture.js";

const api="http://127.0.0.1:8788/api/artifacts/";

test("阶梯金额、末次登记和二分定位，Excel 回读后修改和刷新仍动态查找",async({sheet,page,request,context,baseURL},info)=>{
  const {write,cell,commit}=sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(()=>navigator.clipboard.writeText("10\t2\t甲\n20\t5\t乙\n40\t9\t甲\n80\t12\t丙"));
  await commit(()=>page.keyboard.press("Control+v"));
  const formulas=[
    "=VLOOKUP(35,A1:B4,2)", "=MATCH(35,A1:A4)", "=LOOKUP(39,A1:A4,B1:B4)",
    "=XLOOKUP(35,A1:A4,B1:B4,0,1,2)", '=XLOOKUP("甲",C1:C4,B1:B4,,0,-1)',
    '=XMATCH("甲",C1:C4,0,-1)', "=IFNA(VLOOKUP(35,A1:B4,2,FALSE),99)",
    "=XMATCH(35,A1:A4,-1,2)", "=XLOOKUP(20,A1:A4,B1:B4,1/0)",
  ];
  for (const [i,formula] of formulas.entries()) await write(formula,i,3);
  const verify=async(changed=false)=>{
    const v=changed?"27":"9";
    for (const [i,text] of ["5","2","5",v,v,"3","99","2","5"].entries()) await expect(cell(i,3)).toHaveText(text);
  };
  await verify();
  await write("27",2,1);
  await verify(true);
  await sheet.click("撤销");
  await verify();
  await cell(4,3).click();
  await page.screenshot({path:info.outputPath("lookup.png")});
  const download=await request.get(api+sheet.id+"/export/xlsx");
  expect(download.ok()).toBeTruthy();
  const buffer=await download.body();
  await writeFile(info.outputPath("lookup.xlsx"),buffer);
  const files=unzipSync(buffer), tab="xl/worksheets/sheet1.xml";
  const xml=strFromU8(files[tab]);
  expect(xml).toContain("_xlfn.XMATCH(");
  expect(xml).toContain("_xlfn.XLOOKUP(");
  // A stale cached #N/A from another spreadsheet program must not lock in a miss.
  const stale=xml.replace(/<c r="D6"([^>]*)><f>([^<]+)<\/f><v>3<\/v>/,'<c r="D6"$1 t="e"><f>$2</f><v>#N/A</v>');
  expect(stale).not.toEqual(xml);
  files[tab]=strToU8(stale);
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"阶梯查找.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:Buffer.from(zipSync(files)),
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await verify();
    await cell(5,3).click();
    await expect(page.getByRole("textbox",{name:"公式栏",exact:true})).toHaveValue(formulas[5]);
    await cell(2,1).dblclick();
    const input=page.locator("input.ss-grid__editor");
    await input.fill("27");
    await input.press("Enter");
    await verify(true);
    await expect(page.locator(".ss__status")).toContainText("已同步");
    await page.reload();
    await verify(true);
  } finally {await request.delete(api+id);}
});

test("未找到、除零、失效引用和未知函数的显示、复制及 TSV 一致，IFNA 只替换未找到",async({sheet,page,context,baseURL,request})=>{
  const {write,cell}=sheet;
  const samples=[
    ["=MATCH(7,B1:B3,0)","#N/A"],["=1/0","#DIV/0!"],["=IFNA(A1,42)","42"],["=IFNA(A2,99)","#DIV/0!"],
    ["=ISNA(A2)","FALSE"],["=ISERR(A1)","FALSE"],["=ISERR(A2)","TRUE"],["=ISNA(#N/A)","TRUE"],
    ["=IFERROR(A2,7)","7"],["=NA()","#N/A"],["=UNKNOWNFUNC()","#NAME?"],["=VLOOKUP(1,B1:B3,3,FALSE)","#REF!"],
  ];
  for (const [i,[f,expected]] of samples.entries()) {
    await write(f,i);
    await expect(cell(i)).toHaveText(expected);
  }
  await page.reload();
  await expect(cell(0)).toHaveText("#N/A");
  const tsv=await request.get(api+sheet.id+"/export/tsv");
  expect((await tsv.text()).trim().split(/\r?\n/)).toEqual(samples.map(v=>v[1]));
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await sheet.select(0,0,1,0);
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(async()=>(await navigator.clipboard.readText()).replaceAll("\r","").trim())).toBe("=MATCH(7,B1:B3,0)\n=1/0");
  await cell(0,2).click({button:"right"});
  await sheet.commit(()=>page.getByRole("menuitem",{name:"仅粘贴数值",exact:true}).click());
  await expect(cell(0,2)).toHaveText("#N/A");
  await expect(cell(1,2)).toHaveText("#DIV/0!");
});

test("工号前导零、通配符转义及反向匹配支持键入补全和鼠标选区",async({sheet,page,context,baseURL})=>{
  const {cell,commit,write,select}=sheet;
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await cell().click();
  await page.evaluate(()=>navigator.clipboard.writeText("007\t甲\n7\t乙\n工号*\t丙\n工号X\t丁\n工号XX\t戊"));
  await commit(()=>page.keyboard.press("Control+v"));
  await cell(0,2).click();
  await page.keyboard.type("=XMAT");
  const input=page.locator("input.ss-grid__editor");
  await expect(page.getByRole("option",{name:/XMATCH/})).toBeVisible();
  await input.press("Tab");
  await expect(input).toHaveValue("=XMATCH(");
  await page.keyboard.insertText('"工号?",');
  await select(0,0,4,0);
  await page.keyboard.insertText(",2,-1");
  await expect(input).toHaveValue('=XMATCH("工号?",A1:A5,2,-1');
  await commit(()=>input.press("Enter"));
  await expect(cell(0,2)).toHaveText("4");
  for (const [i,[formula,text]] of [
    ['=XLOOKUP("007",A:A,B:B)',"甲"],['=XLOOKUP(7,A:A,B:B)',"乙"],
    ['=VLOOKUP("工号~*",A1:B5,2,FALSE)',"丙"],['=XLOOKUP("工号*",A1:A5,B1:B5,,2,-1)',"戊"],
    ['=COUNTIF(A1:A5,"工号?")',"2"],['=XMATCH("工号*",A1:A5)',"3"],
  ].entries()) {
    await write(formula,i+1,2);
    await expect(cell(i+1,2)).toHaveText(text);
  }
});
