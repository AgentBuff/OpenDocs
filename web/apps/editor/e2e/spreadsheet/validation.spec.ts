import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";

const rule = (p:Page) => p.getByRole("dialog",{name:"数据验证",exact:true});
const calendar = (p:Page) => p.getByRole("dialog",{name:/选择日期/});
const openRules = async (p:Page,row=0,column=0)=>{
  await p.locator('[data-cell="'+row+':'+column+'"]').click({button:"right"});
  await p.getByRole("menuitem",{name:"数据验证",exact:true}).click();
  await expect(rule(p)).toBeVisible();
};
const day=(p:Page,label:string)=>calendar(p).getByRole("button",{name:label,exact:true});
async function dates(p:Page) {
  await openRules(p);
  await rule(p).getByLabel("验证规则").selectOption("date");
  await rule(p).getByLabel("开始日期").fill("2028-03-02");
  await rule(p).getByLabel("结束日期").fill("2028-03-01");
  const save=rule(p).getByText("应用验证");
  await save.click();
  await expect(rule(p).getByRole("alert")).toContainText("开始日期不能晚于结束日期");
  await rule(p).getByLabel("开始日期").fill("2028-02-27");
  await rule(p).getByLabel("错误提示").fill("请填写规定日期");
  await save.click();
}

test("日历边界、键盘跨月、保存和撤销日期格式，手输日期参与计算",async({sheet,page})=>{
  await sheet.select(0,0,2,0);
  await sheet.commit(()=>dates(page));
  await page.getByRole("button",{name:"选择日期 A1"}).click();
  await expect(day(page,"2028-02-26")).toBeDisabled();
  await expect(day(page,"2028-03-02")).toBeDisabled();
  await expect(day(page,"2028-02-29")).toBeEnabled();
  await sheet.commit(()=>day(page,"2028-02-29").click());
  await expect(sheet.cell(0)).toHaveText("2028-02-29");
  await expect(page.locator(".ss__formula-input")).toHaveValue("2028-02-29");
  expect(await sheet.cell(0).locator(".ss-grid__value").evaluate(el=>el.scrollWidth<=el.clientWidth)).toBe(true);
  const saved=(await sheet.read()).sheet.cells[0];
  expect(saved.style?.numberFormat).toBe("yyyy-mm-dd");
  expect(saved.value).toBe(Date.UTC(2028,1,29)/86400000+25569);
  await sheet.click("撤销");
  expect((await sheet.read()).sheet.cells).toHaveLength(0);
  await sheet.click("重做");
  await sheet.cell(0).click();
  await page.keyboard.press("Alt+ArrowDown");
  await expect(day(page,"2028-02-29")).toBeFocused();
  await page.keyboard.press("ArrowRight");
  await expect(day(page,"2028-03-01")).toBeFocused();
  await sheet.commit(()=>page.keyboard.press("Enter"));
  await sheet.write("2028/2/28",1);
  await sheet.write("=A1-A2",0,1);
  await expect(sheet.cell(0,1)).toHaveText("2");
  await page.reload();
  await expect(sheet.cell(0)).toHaveText("2028-03-01");
  await expect(sheet.cell(1)).toHaveText("2028-02-28");
  await sheet.cell(2).dblclick();
  await page.locator(".ss-grid__editor").fill("2028-02-30");
  await page.keyboard.press("Enter");
  await expect(page.getByRole("alert")).toContainText("请填写规定日期");
  expect((await sheet.read()).sheet.cells.some(c=>c.row===2)).toBe(false);
});

test("分散区域批量建规则，搜索、键盘选择、修改原规则、清空和取消",async({sheet,page})=>{
  await sheet.cell(0).click();
  await sheet.cell(0,2).click({modifiers:["ControlOrMeta"]});
  await openRules(page);
  await rule(page).getByRole("textbox", { name: "下拉选项", exact: true }).fill("待处理；完成,待处理\n001;确认");
  const saved=await sheet.commit(()=>rule(page).getByText("应用验证").click());
  expect(saved.metadata.dataValidations).toHaveLength(2);
  const first=saved.metadata.dataValidations.find(r=>r.range.startColumn===0)!;
  expect(first.kind).toEqual({type:"list",value:["待处理","完成","001","确认"]});
  const trigger=page.getByRole("button",{name:"展开 A1 下拉选项"});
  await expect(page.getByRole("button",{name:"展开 B1 下拉选项"})).toHaveCount(0);
  await trigger.click();
  const input=page.getByRole("combobox",{name:"搜索下拉选项"});
  await input.fill("完成");
  await expect(page.getByRole("option")).toHaveCount(1);
  await sheet.commit(()=>input.press("Enter"));
  await expect(sheet.cell(0)).toHaveText("完成");
  await openRules(page);
  await rule(page).getByRole("textbox", { name: "下拉选项", exact: true }).fill("进行中\n完成");
  await rule(page).getByLabel("允许空白").uncheck();
  const edited=await sheet.commit(()=>rule(page).getByText("保存修改").click());
  expect(edited.metadata.dataValidations).toHaveLength(2);
  expect(edited.metadata.dataValidations.find(r=>r.id===first.id)?.kind).toEqual({type:"list",value:["进行中","完成"]});
  await trigger.click();
  const list=page.getByRole("dialog",{name:"下拉选择 A1"});
  await expect(list.getByRole("button",{name:"清空"})).toHaveCount(0);
  await list.press("Escape");
  await expect(list).toBeHidden();
  await sheet.write("001",0,2);
  expect((await sheet.read()).sheet.cells.find(c=>c.column===2)?.value).toBe("001");
  await page.getByRole("button",{name:"展开 C1 下拉选项"}).click();
  await sheet.commit(()=>page.getByRole("dialog").getByText("清空").click());
  await expect(sheet.cell(0,2)).toHaveText("");
});

test("外部粘贴只转换日期列，越界时整批拒绝",async({page,sheet,context,baseURL})=>{
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await sheet.select(0,0,1,0);
  await sheet.commit(()=>dates(page));
  await sheet.cell(0).click();
  const paste=async (text:string)=>{
    await page.evaluate(value=>navigator.clipboard.writeText(value),text);
    await sheet.button("粘贴").click();
  };
  await paste("2028-02-29\t备注\n2028-03-02\t其他");
  await expect(page.getByRole("alert")).toContainText("请填写规定日期");
  expect((await sheet.read()).sheet.cells).toHaveLength(0);
  const result=await sheet.commit(()=>paste("2028-02-29\t2028-02-29\n2028年3月1日\t其他"));
  expect(result.cells.find(c=>c.column===1 && c.row===0)?.value).toBe("2028-02-29");
  await expect(sheet.cell(1)).toHaveText("2028-03-01");
  await sheet.click("撤销");
  expect((await sheet.read()).sheet.cells).toHaveLength(0);
});

test("名单内员工能填写本行日期，不暴露其他行，撤权后关闭日历",async({sheet,page,browser,request})=>{
  await sheet.select(0,0,1,0);
  await sheet.commit(()=>dates(page));
  const url="http://127.0.0.1:8788/api/artifacts/"+sheet.id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign=(allow:boolean)=>request.patch(url+"/spreadsheet-protections",{data:{
    expectedRevision:allow?2:3,expectedVersion:allow?0:1,enabled:true,wholeRow:true,sheetId:"sheet-1",column:0,
    assignments:allow?[{row:0,userId:"writer"}]:[]}});
  expect((await assign(true)).ok()).toBeTruthy();
  const response=await request.get(url+"/snapshot",{headers:sheetHeaders("writer")});
  const masked=(await response.json()).artifact.payload.data.sheets[0].metadata.dataValidations;
  expect(masked).toHaveLength(1);
  expect(masked[0]).toMatchObject({kind:{type:"date"},range:{startRow:0,endRow:0,startColumn:0,endColumn:0}});
  expect(JSON.stringify(masked)).not.toContain("请填写规定日期");
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    const button=peer.getByRole("button",{name:"选择日期 A1"});
    await expect(button).toBeVisible();
    await button.click();
    await day(peer,"2028-02-29").click();
    await expect(peer.locator('[data-cell="0:0"]')).toHaveText("2028-02-29");
    await expect(peer.getByRole("button",{name:"选择日期 A2"})).toHaveCount(0);
    await expect(sheet.cell(0)).toHaveText("2028-02-29");
    await button.click();
    await expect(calendar(peer)).toBeVisible();
    expect((await assign(false)).ok()).toBeTruthy();
    await expect(calendar(peer)).toHaveCount(0);
    await expect(peer.locator('[data-cell="0:0"]')).toHaveAttribute("data-access","hidden");
    await expect(button).toHaveCount(0);
  } finally {await peer.close();}
});

test("1904 日期系统严格 XLSX 往返，零值、闰日、日历、查找和打印使用同一日期",async({page,sheet,request})=>{
  const {unzipSync,zipSync,strToU8,strFromU8}=await import("fflate");
  const api="http://127.0.0.1:8788/api/artifacts/";
  const imports:string[]=[];
  const exportBook=async(id:string)=> {
    const response=await request.get(api+id+"/export/xlsx");
    expect(response.ok()).toBeTruthy();
    return response.body();
  };
  async function reopen(buffer:Buffer) {
    const response=await request.post(api+"import",{multipart:{mode:"strict",file:{
      name:"闰年.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer,
    }}});
    expect(response.ok(),await response.text()).toBeTruthy();
    const {id}=await response.json();
    imports.push(id);
    await page.goto("/?doc="+id);
    await expect(sheet.cell()).toBeVisible();
    return id;
  }
  await sheet.write("日期",0,1);
  const archive=unzipSync(await exportBook(sheet.id));
  const book="xl/workbook.xml";
  archive[book]=strToU8(strFromU8(archive[book]).replace("<bookViews>",'<workbookPr date1904="1"/><bookViews>'));
  try {
    const source=await reopen(Buffer.from(zipSync(archive)));
    await sheet.select(0,0,1,0);
    await openRules(page);
    await rule(page).getByLabel("验证规则").selectOption("date");
    await rule(page).getByLabel("开始日期").fill("1904-01-01");
    await rule(page).getByLabel("结束日期").fill("1904-03-01");
    await rule(page).getByText("应用验证").click();
    await expect(page.locator(".ss-validation-note")).toContainText("1904-01-01 至 1904-03-01");
    await sheet.cell(0).dblclick();
    await page.locator(".ss-grid__editor").fill("1904-01-01");
    await page.keyboard.press("Enter");
    await expect(sheet.cell(0)).toHaveText("1904-01-01");
    await page.getByRole("button",{name:"选择日期 A2"}).click();
    await day(page,"1904-02-29").click();
    await expect(sheet.cell(1)).toHaveText("1904-02-29");
    await expect(page.locator(".ss__status")).toContainText("已同步");
    const copy=await reopen(await exportBook(source));
    const data=(await (await request.get(api+copy+"/snapshot")).json()).artifact.payload.data;
    expect(data.metadata.dateSystem).toBe("excel1904");
    expect(data.sheets[0].metadata.dataValidations[0].kind.value).toEqual({min_serial:0,max_serial:60});
    expect(data.sheets[0].cells).toEqual(expect.arrayContaining([expect.objectContaining({row:0,column:0,value:0}),
      expect.objectContaining({row:1,column:0,value:59})]));
    await expect(sheet.cell(0)).toHaveText("1904-01-01");
    await expect(sheet.cell(1)).toHaveText("1904-02-29");
    await sheet.cell(1).click();
    await expect(page.locator(".ss__formula-input")).toHaveValue("1904-02-29");
    await page.keyboard.press("ControlOrMeta+f");
    const search=page.getByLabel("查找内容",{exact:true});
    await search.fill("1904-02-29");
    await expect(sheet.cell(1)).toHaveAttribute("data-search","match");
    await search.press("Escape");
    await page.keyboard.press("ControlOrMeta+p");
    const preview=page.getByRole("dialog",{name:"打印预览"});
    await expect(preview.locator('[data-address="A1"]')).toHaveText("1904-01-01");
    await expect(preview.locator('[data-address="A2"]')).toHaveText("1904-02-29");
  } finally {for (const id of imports) await request.delete(api+id);}
});
