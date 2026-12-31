import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const base = "http://127.0.0.1:8788/api/artifacts/";
const dialog = (page: Page) => page.getByRole("dialog",{name:"打印预览"});
const print = (page: Page) => dialog(page).getByRole("button",{name:"打印 / 另存 PDF"});
async function pdf(page: Page) {
  await page.evaluate(()=>{window.print=()=>{document.body.dataset.printCalled="yes";};});
  await expect(print(page)).toBeEnabled();
  await print(page).click();
  await expect(page.locator("body")).toHaveAttribute("data-print-called","yes");
  const bytes = await page.pdf({printBackground:true, preferCSSPageSize:true});
  await page.evaluate(()=>{ delete document.body.dataset.printCalled;window.dispatchEvent(new Event("afterprint"));});
  const {getDocument} = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const task = getDocument({data:new Uint8Array(bytes), useSystemFonts:true});
  try {
    const doc = await task.promise;
    const pages = [];
    for (let i=1; i<=doc.numPages; i++) {
      const p = await doc.getPage(i);
      const content = await p.getTextContent();
      const text = content.items.map(item=>"str" in item ? item.str : "").join("").replace(/\s/g,"");
      const {width,height} = p.getViewport({scale:1});
      pages.push({text,width,height});
    }
    return pages;
  } finally { await task.destroy(); }
}

test("真实打印分页覆盖屏幕外的公式和末行，跳过隐藏行，横向重复标题，工作簿另起一页", async ({page,sheet,request})=>{
  const transactionId = crypto.randomUUID();
  const patches: Record<string,unknown>[] = [
    {type:"setCell",row:0,column:0,value:"Header"},
    {type:"setCell",row:2,column:0,value:"Excluded"},
    {type:"setRowLayout",startRow:2,endRow:2,hidden:true},
    {type:"setCell",row:69,column:0,value:"LastRow"},
    {type:"setCell",row:69,column:1,formula:"=1234+321"},
    {type:"createSheet",id:"other",name:"Second"},
    {type:"setCell",sheetId:"other",row:0,column:0,value:"OtherPage"},
  ];
  const response = await request.post(base+sheet.id+"/transactions", {
    headers:{"if-match":'"1"',"x-transaction-id":transactionId},
    data:{protocolVersion:1,baseRevision:1,transactionId,artifactId:sheet.id,origin:"local",actorId:"print",intentId:crypto.randomUUID(),
      commands:patches.map(payload=>({typeId:"spreadsheet."+payload.type,commandId:crypto.randomUUID(),payload:{sheetId:"sheet-1",...payload}}))},
  });
  expect(response.ok(),await response.text()).toBeTruthy();
  await page.reload();
  await expect(sheet.cell()).toHaveText("Header");
  await sheet.cell().click();
  await page.keyboard.press("ControlOrMeta+p");
  const d = dialog(page);
  await expect(d.locator('[data-address="A1"]')).toHaveText("Header");
  await d.getByLabel("纸张方向").selectOption("横向");
  await d.getByLabel("重复标题").selectOption("first");
  await d.getByRole("button",{name:"下一页"}).click();
  await expect(d.locator('[data-address="A1"]')).toHaveText("Header");
  const jump = d.getByLabel("预览页码");
  await jump.fill("3");
  await jump.press("Enter");
  await d.getByLabel("预览比例").selectOption("1.5");
  await expect(d.locator('[data-address="B70"]')).toHaveText("1555");
  expect(await d.locator(".ss-print__viewport").evaluate(el=>el.scrollWidth>el.clientWidth)).toBe(true);
  const output = await pdf(page);
  expect(output).toHaveLength(3);
  for (const p of output) {
    expect(p.width).toBeGreaterThan(p.height);
    expect(p.text).toContain("Header");
    expect(p.text).not.toMatch(/Excluded|OtherPage|1234\+321/);
  }
  expect(output[2].text).toContain("LastRow1555");
  await d.getByLabel("打印范围").selectOption("book");
  await d.getByLabel("缩放").selectOption("page");
  await expect(d.locator("nav label")).toHaveText("/ 2");
  const book = await pdf(page);
  expect(book).toHaveLength(2);
  expect(book[0].text).toContain("LastRow1555");
  expect(book[1].text).toContain("OtherPage");
  await page.keyboard.press("Escape");
  await expect(d).toHaveCount(0);
  expect((await sheet.read()).revision).toBe(2);
});

test("选定区域只打印选区，合并格和加粗保留，关闭后撤销记录不变",async ({page,sheet})=>{
  await sheet.write("Outside");
  await sheet.write("Merged",1,1);
  await sheet.click("加粗");
  await sheet.select(1,1,1,2);
  await sheet.commit(async()=>{
    await sheet.button("合并选项").click();
    await page.getByRole("menuitem",{name:"合并单元格",exact:true}).click();
  });
  await sheet.button("打印").click();
  const d = dialog(page);
  await d.getByLabel("打印范围").selectOption("selection");
  await expect(d.locator('[data-address="A1"]')).toHaveCount(0);
  await expect(d.locator(".ss-print__cell")).toHaveCount(1);
  await expect(d.locator(".ss-print__cell")).toHaveCSS("font-weight","700");
  const pages = await pdf(page);
  expect(pages).toHaveLength(1);
  expect(pages[0].text).toContain("Merged");
  expect(pages[0].text).not.toContain("Outside");
  await d.getByRole("button",{name:"取消"}).click();
  await sheet.click("撤销");
  expect((await sheet.read()).sheet.metadata.mergedRanges).toEqual([]);
});

test("名单员工只能打印本人行，预览期间收回权限后不能提交旧预览",async ({browser,request,sheet})=>{
  const url=base+sheet.id;
  await sheet.write("Mine");
  await sheet.write("PrivateOther",1);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const change = async (enabled:boolean) => request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:enabled?0:1,expectedRevision:3,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true,
    assignments:enabled?[{row:0,userId:"writer"}]:[],
  }});
  expect((await change(true)).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(peer.locator('[data-cell="0:0"]')).toHaveText("Mine");
    await peer.locator(".ssr__homebar").getByRole("button",{name:"打印",exact:true}).click();
    const pages=await pdf(peer);
    expect(pages[0].text).toContain("Mine");
    expect(pages[0].text).not.toContain("PrivateOther");
    expect((await change(false)).ok()).toBeTruthy();
    await expect(dialog(peer)).toHaveCount(0);
    await expect(peer.locator(".ss-print-output")).toHaveCount(0);
    await expect(peer.locator('[data-cell="0:0"]')).toHaveAttribute("data-access","hidden");
  } finally {await peer.close();}
});

test("只读成员按个人筛选打印，禁止复制后关闭预览和打印入口",async ({browser,request,sheet})=>{
  const url = base + sheet.id;
  await sheet.write("Team");
  await sheet.write("Skip",1);
  await sheet.write("Keep",2);
  expect((await request.put(url+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const before=await (await request.get(url+"/security")).json();
  expect((await request.put(url+"/security",{data:{...before,watermark:true,caption:"TEAM-ONLY"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("reader"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(peer.locator('[data-cell="2:0"]')).toHaveText("Keep");
    await peer.getByRole("button",{name:"个人筛选",exact:true}).click();
    await peer.getByRole("button",{name:"筛选 A 列"}).click();
    const panel = peer.getByRole("dialog",{name:"筛选 A 列"});
    await panel.getByLabel("Skip").uncheck();
    await panel.getByText("确定").click();
    await expect(peer.locator('[data-cell="1:0"]')).toHaveCount(0);
    const button=peer.getByRole("button",{name:"打印",exact:true});
    await button.click();
    const pages=await pdf(peer);
    expect(pages[0].text).toContain("Keep");
    expect(pages[0].text).toContain("TEAM-ONLY");
    expect(pages[0].text).toContain("reader");
    expect(pages[0].text).not.toContain("Skip");
    const security = await (await request.get(url+"/security")).json();
    expect((await request.put(url+"/security",{data:{...security,allowCopy:false}})).ok()).toBeTruthy();
    await expect(dialog(peer)).toHaveCount(0);
    await expect(button).toHaveCount(0);
    await peer.keyboard.press("ControlOrMeta+p");
    await expect(dialog(peer)).toHaveCount(0);
  } finally {await peer.close();}
});

test("分散选区分开打印，跳过中间的未选内容",async({page,sheet})=>{
  await sheet.write("Left");
  await sheet.write("Middle",0,1);
  await sheet.write("Right",0,2);
  await sheet.cell().click();
  await sheet.cell(0,2).click({modifiers:["ControlOrMeta"]});
  await sheet.button("打印").click();
  await dialog(page).getByLabel("打印范围").selectOption("selection");
  await expect(dialog(page).locator("nav label")).toHaveText("/ 2");
  const pages=await pdf(page);
  expect(pages).toHaveLength(2);
  expect(pages[0].text).toContain("Left");
  expect(pages[1].text).toContain("Right");
  for (const output of pages) expect(output.text).not.toContain("Middle");
});

test("工作表图片加载完成后打印，图表在单独一页输出",async({page,sheet},info)=>{
  const {mediaPng}=await import("../support/mediaFixture.js");
  await sheet.write("Category");
  await sheet.write("Sales",0,1);
  await sheet.write("North",1);
  await sheet.write("35",1,1);
  await sheet.write("South",2);
  await sheet.write("78",2,1);
  await sheet.cell(3,1).click();
  await page.getByRole("tab",{name:"插入",exact:true}).click();
  const insert=page.getByRole("toolbar",{name:"插入",exact:true});
  await sheet.commit(async()=>{
    const picker=page.waitForEvent("filechooser");
    await insert.getByRole("button",{name:"图片",exact:true}).click();
    await page.getByRole("menuitem",{name:"单元格图片",exact:true}).click();
    await (await picker).setFiles({name:"Test.png",mimeType:"image/png",buffer:mediaPng});
  });
  await sheet.select(0,0,2,1);
  await sheet.commit(async()=>{
    await insert.getByRole("button",{name:"图表",exact:true}).click();
    await page.getByRole("menuitem",{name:"柱状图",exact:true}).click();
  });
  await page.keyboard.press("ControlOrMeta+p");
  const d=dialog(page);
  await expect(d.locator(".ss-print__grid img")).toHaveJSProperty("naturalWidth",120);
  await expect(d.locator("nav label")).toHaveText("/ 2");
  await d.getByRole("button",{name:"下一页"}).click();
  await expect(d.locator("svg")).toContainText("North");
  await page.screenshot({path:info.outputPath("preview.png")});
  const pages=await pdf(page);
  expect(pages).toHaveLength(2);
  expect(pages[1].text).toContain("North");
});

test("已有预览在最终核验失败时不发起打印，关闭后可以重新验证",async({page,sheet})=>{
  await sheet.write("CONFIDENTIAL");
  await sheet.button("打印").click();
  const d=dialog(page);
  await expect(print(page)).toBeEnabled();
  await page.evaluate(()=>{ window.print=()=>{ document.body.dataset.unverified="printed"; }; });
  // Simulate an access rejection after the data was previewed, before a
  // permission change notification can reach the open editor.
  const path = "**/artifacts/"+sheet.id+"/access";
  await page.route(path,route=>route.fulfill({status:403,json:{error:"权限已收回",code:"forbidden"}}));
  await print(page).click();
  await expect(d.getByRole("alert")).toBeVisible();
  await expect(d.locator(".ss-print__page")).toHaveCount(0);
  await expect(page.locator(".ss-print-output")).toHaveCount(0);
  await expect(page.locator("body")).not.toHaveAttribute("data-unverified","printed");
  await page.unroute(path);
  await d.getByRole("button",{name:"取消"}).click();
  await sheet.button("打印").click();
  await expect(print(page)).toBeEnabled();
});

test("脱敏提示只用于查看，个人筛选的候选项和实际 PDF 均不带他人尾号",async ({browser,request,sheet})=>{
  const url=base+sheet.id;
  await sheet.write("Contact");
  await sheet.write("Mine",1);
  await sheet.write("13800004729",2);
  const assignments=[{row:1,userId:"writer"},{row:2,userId:"second"}];
  for (const {userId} of assignments) {
    expect((await request.put(url+"/collaborators/"+userId,{data:{role:"editor"}})).status()).toBe(204);
  }
  for(const action of [{expectedVersion:0,assignments},{expectedVersion:1,maskRules:[{column:0,kind:"mobile"}]}]){
    const res=await request.patch(url+"/spreadsheet-protections",{data:{sheetId:"sheet-1",column:0,enabled:true,
      wholeRow:true,publicHeader:true,expectedRevision:4,...action}});
    expect(res.status(),await res.text()).toBe(200);
  }
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(peer.locator('[data-cell="2:0"]')).toHaveText("•••• 4729");
    await peer.getByRole("tab",{name:"数据",exact:true}).click();
    await peer.getByRole("toolbar",{name:"数据",exact:true}).getByRole("button",{name:"筛选视图",exact:true}).click();
    await peer.getByRole("menuitem",{name:"开启个人筛选",exact:true}).click();
    await peer.getByRole("button",{name:"筛选 A 列",exact:true}).click();
    const picker=peer.getByRole("dialog",{name:"筛选 A 列"});
    await expect(picker.getByLabel("Mine")).toBeVisible();
    await expect(picker).not.toContainText("4729");
    await picker.getByRole("searchbox").press("Escape");
    await peer.getByRole("button",{name:"退出个人筛选"}).click();
    await peer.getByRole("tab",{name:"开始",exact:true}).click();
    await expect(peer.locator('[data-cell="2:0"]')).toHaveText("•••• 4729");
    await peer.locator(".ssr__homebar").getByRole("button",{name:"打印",exact:true}).click();
    const text=(await pdf(peer)).map(p=>p.text).join("");
    expect(text).toContain("Mine");
    expect(text).not.toContain("4729");
  } finally { await peer.close(); }
});

test("工作表打印纳入展开到最后一列的 XLOOKUP 和整块引用",async ({page,sheet})=>{
  const {cell,write}=sheet;
  for(const [i,n] of [1,17,8592,2,34,6731].entries()) await write(String(n),Math.floor(i/3),i%3);
  await write("=XLOOKUP(2,A1:A2,B1:C2)",0,4);
  await write("=E1#",2,4);
  await expect(cell(2,5)).toHaveText("6731");
  await cell().click();
  await page.keyboard.press("ControlOrMeta+p");
  for(const address of ["F1","F3"]) await expect(dialog(page).locator('[data-address="'+address+'"]')).toHaveText("6731");
  const pages=await pdf(page);
  expect(pages.flatMap(p=>p.text.match(/6731/g)??[])).toHaveLength(3);
});
