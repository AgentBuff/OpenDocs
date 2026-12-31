import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const api="http://127.0.0.1:8788/api/artifacts/";
const grid=(page:Page)=>page.locator(".ss-grid__editor");
const bar=(page:Page)=>page.getByRole("textbox",{name:"公式栏"});
const percent=(page:Page)=>page.getByTitle("百分比",{exact:true}).click();
const paste=async(page:Page,text:string)=>{
  await page.evaluate(value=>navigator.clipboard.writeText(value),text);
  await page.locator(".ssr__homebar").getByRole("button",{name:"粘贴",exact:true}).click();
};

test("预设百分比后键入、编辑和公式栏提交，显示不改变底层精度",async({page,sheet})=>{
  await sheet.select(0,0,4,0);
  await sheet.commit(()=>percent(page));
  await sheet.cell().click();
  await sheet.commit(async()=>{
    await page.keyboard.type("10");
    await grid(page).press("Enter");
  });
  await sheet.write("0.1",1);
  await sheet.write("-22.025%",2);
  await sheet.write("1",3);
  await sheet.write("=SUM(A1:A4)",4);
  for (const [i,text] of ["10.00%","10.00%","-22.03%","1.00%","-1.03%"].entries())
    await expect(sheet.cell(i)).toHaveText(text);
  await sheet.cell(2).dblclick();
  await expect(grid(page)).toHaveValue("-22.025%");
  await grid(page).press("Escape");
  await sheet.cell(2).click();
  await expect(bar(page)).toHaveValue("-22.025%");
  await sheet.commit(async()=>{
    await bar(page).fill("125.015");
    await bar(page).press("Enter");
  });
  await expect(sheet.cell(2)).toHaveText("125.02%");
  expect((await sheet.read()).sheet.cells.slice(0,4).map(c=>c.value)).toEqual([0.1,0.1,1.25015,0.01]);
  await sheet.click("撤销");
  await expect(sheet.cell(2)).toHaveText("-22.03%");
  await page.reload();
  await expect(sheet.cell(4)).toHaveText("-1.03%");
  await sheet.cell(4).dblclick();
  await expect(grid(page)).toHaveValue("=SUM(A1:A4)");
});

test("金额、日期时间、百分比与耗时可直接计算，XLSX 严格重导保留数值与格式",async({page,sheet,request},info)=>{
  await page.setViewportSize({width:1360,height:820});
  for (const [i,label] of ["金额","折扣率","优惠金额","到账日","入账时刻","耗时"].entries()) await sheet.write(label,0,i);
  await sheet.write("￥1,234.50",1);
  await sheet.write("12.5%",1,1);
  await sheet.write("=ROUND(A2*B2,2)",1,2);
  await sheet.write("2028年2月29日",1,3);
  await sheet.write("1:05:06 pm",1,4);
  await sheet.write("36:15",1,5);
  await sheet.write("($2,400.00)",2);
  await sheet.write("25％",2,1);
  await sheet.write("=A3*B3",2,2);
  await sheet.write("2028/3/1",2,3);
  await sheet.write("09:30",2,4);
  await sheet.write("28:00:01",2,5);
  const verify=async()=>{
    const expected=[
      ["¥1,234.50","12.5%","154.31","2028-02-29","13:05:06","36:15:00"],
      ["-$2,400.00","25%","-600","2028/03/01","09:30","28:00:01"],
    ];
    for (const [r,row] of expected.entries()) for (const [c,text] of row.entries()) await expect(sheet.cell(r+1,c)).toHaveText(text);
  };
  await verify();
  await sheet.cell(1,2).click();
  await page.screenshot({path:info.outputPath("numeric-entry.png"),animations:"disabled"});
  const before=(await sheet.read()).sheet.cells;
  const file=await request.get(api+sheet.id+"/export/xlsx");
  expect(file.ok()).toBeTruthy();
  const imported=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"金额与日期.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:await file.body(),
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id}=await imported.json();
  try {
    await page.goto("/?doc="+id);
    await verify();
    const cells=(await (await request.get(api+id+"/snapshot")).json()).artifact.payload.data.sheets[0].cells;
    for(const cell of before.filter(c=>typeof c.value==="number" && !c.formula)) {
      expect(cells.find((c:{row:number;column:number})=>c.row===cell.row && c.column===cell.column).value).toBeCloseTo(cell.value as number,10);
    }
  } finally {await request.delete(api+id);}
});

test("Ctrl+Enter 对不同模板逐格解析，同一事务撤销格式与内容",async({page,sheet})=>{
  await sheet.cell(0,1).click();
  await sheet.commit(()=>percent(page));
  await sheet.cell(0,2).click();
  await sheet.commit(async()=>{
    await page.keyboard.press("Control+1");
    const dialog=page.getByRole("dialog").filter({hasText:"数字格式"});
    await dialog.getByLabel("数字格式").selectOption("文本");
    await dialog.getByRole("button",{name:"确定"}).click();
  });
  const batch=async(value:string)=>sheet.commit(async()=>{
    await bar(page).fill(value);
    await bar(page).press("Control+Enter");
  });
  await sheet.select(0,0,0,2);
  const result=await batch("25");
  expect(result.cells.map(c=>c.value)).toEqual([25,0.25,"25"]);
  await expect(sheet.cell(0,1)).toHaveText("25.00%");
  await sheet.click("撤销");
  await expect(sheet.cell(0,1)).toHaveText("");
  await sheet.select(0,0,0,2);
  const explicit=await batch("12.5%");
  expect(explicit.cells.map(c=>c.value)).toEqual([0.125,0.125,"12.5%"]);
  expect(explicit.cells.map(c=>c.style?.numberFormat)).toEqual(["0.0%","0.00%","@"]);
  await sheet.select(1,0,2,2);
  const uniform=await batch("¥1,234.50");
  expect(uniform.cells.filter(c=>c.row>0 && c.value===1234.5 && c.style?.numberFormat==="¥#,##0.00")).toHaveLength(6);
  await sheet.click("撤销");
  expect((await sheet.read()).sheet.cells.filter(c=>c.row>0)).toHaveLength(0);
});

test("外部粘贴带单位金额和比例，普通 CSV 仍分列，显式文本与长编号保持原样",async({page,context,baseURL,sheet})=>{
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await sheet.cell(0,0).click();
  await sheet.commit(()=>paste(page,"￥1,234.56"));
  await expect(sheet.cell()).toHaveText("¥1,234.56");
  await expect(sheet.cell(0,1)).toHaveText("");
  await sheet.cell(1,0).click();
  const data=await sheet.commit(()=>paste(page,"10%\t1,250.50\t0.5％\n0.1\t￥8,950.00\t12.345%"));
  expect(data.cells.filter(c=>c.row>0).map(c=>c.value)).toEqual([.1,1250.5,.005,.1,8950,.12345]);
  await sheet.cell(3,0).click();
  const csv=await sheet.commit(()=>paste(page,"1,234"));
  expect(csv.cells.filter(c=>c.row===3).map(c=>c.value)).toEqual([1,234]);
  await sheet.write("'=1+1",4);
  await sheet.write("'12.30%",5);
  await sheet.write("000321",6);
  await sheet.write("123456789012345678",7);
  expect((await sheet.read()).sheet.cells.filter(c=>c.row>=4).map(c=>c.value)).toEqual(["=1+1","12.30%","000321","123456789012345678"]);
  await sheet.write("保留",8,1);
  await sheet.cell(8,0).click();
  await sheet.commit(async()=>{
    await page.keyboard.press("Control+1");
    const dialog=page.getByRole("dialog",{name:"设置单元格格式"});
    await dialog.getByLabel("数字格式").selectOption("文本");
    await dialog.getByRole("button",{name:"确定"}).click();
  });
  const text=await sheet.commit(()=>paste(page,"￥1,234.50"));
  expect(text.cells.filter(c=>c.row===8).map(c=>c.value)).toEqual(["￥1,234.50","保留"]);
});

test("按名单收集时编号保持原文，预设百分比参与本行计算，其他行不可见",async({page,sheet,request,browser})=>{
  await sheet.cell(0,1).click();
  await sheet.commit(()=>percent(page));
  const url=api+sheet.id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign=await request.patch(url+"/spreadsheet-protections",{data:{
    expectedRevision:2,expectedVersion:0,enabled:true,wholeRow:true,sheetId:"sheet-1",column:0,
    assignments:[{row:0,userId:"writer"}]}});
  expect(assign.ok(),await assign.text()).toBeTruthy();
  const policy=await request.get(url+"/spreadsheet-protections");
  expect((await policy.json()).storageEncrypted).toBe(process.env.OO_E2E_ENCRYPTED==="1");
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    const cell=(r:number,c:number)=>peer.locator('[data-cell="'+r+':'+c+'"]');
    await expect(cell(1,0)).toHaveAttribute("data-access","hidden");
    await cell(1,0).click();
    await peer.keyboard.press("Control+Semicolon");
    await expect(grid(peer)).toHaveCount(0);
    for (const [i,value] of ["000046","15","=B1*200","2024-01-01"].entries()) {
      await cell(0,i).dblclick();
      await grid(peer).fill(value);
      await grid(peer).press("Enter");
      await expect(cell(0,i)).toHaveText(["000046","15.00%","30","2024-01-01"][i]);
    }
    await expect.poll(async()=> (await sheet.read()).sheet.cells.map(c=>c.formula || c.value)).toEqual(["000046",.15,"=B1*200","2024-01-01"]);
  } finally {await peer.close();}
});

test("日期时间快捷键可在格内组合，在公式栏替换选中文字，刷新后仍是录入时刻",async({page,sheet})=>{
  const clock=await page.evaluate(()=>new Date(2028,1,29,8,6,5).toISOString());
  await page.clock.setFixedTime(clock);
  await sheet.cell().click();
  await page.keyboard.press("Control+Semicolon");
  await expect(grid(page)).toHaveValue("2028-02-29");
  await grid(page).press("Space");
  await grid(page).press("Control+Shift+Semicolon");
  await expect(grid(page)).toHaveValue("2028-02-29 08:06:05");
  const saved=await sheet.commit(()=>grid(page).press("Enter"));
  expect(saved.cells[0].style?.numberFormat).toBe("yyyy-mm-dd hh:mm:ss");
  expect(saved.cells[0].value).toBeCloseTo(46812+(8*3600+6*60+5)/86400,9);
  await sheet.cell(1).click();
  await bar(page).fill("登记于：待填写。");
  await bar(page).evaluate((input:HTMLInputElement)=>input.setSelectionRange(4,7));
  await bar(page).press("Control+Semicolon");
  await expect(bar(page)).toHaveValue("登记于：2028-02-29。");
  await sheet.commit(()=>bar(page).press("Enter"));
  await sheet.cell(2).click();
  await page.keyboard.press("Meta+Semicolon");
  await expect(grid(page)).toHaveValue("08:06:05");
  await sheet.commit(()=>grid(page).press("Enter"));
  await sheet.cell(3).click();
  await page.keyboard.press("Control+Semicolon");
  await grid(page).press("Escape");
  await expect(sheet.cell(3)).toHaveText("");
  // Restore the actual browser date before revalidating the short-lived test session.
  await page.clock.setFixedTime(new Date());
  await page.reload();
  await expect(sheet.cell()).toHaveText("2028-02-29 08:06:05");
  await expect(sheet.cell(1)).toHaveText("登记于：2028-02-29。");
  await expect(sheet.cell(2)).toHaveText("08:06:05");
});
