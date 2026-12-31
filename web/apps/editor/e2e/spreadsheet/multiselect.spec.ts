import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";

const rules = (page:Page)=>page.getByRole("dialog",{name:"数据验证",exact:true});
const picker = (page:Page)=>page.getByRole("dialog",{name:"下拉选择 A1",exact:true});
const open = (page:Page)=>page.getByRole("button",{name:"展开 A1 下拉选项",exact:true}).click();

test("整列多选、搜索、取消、一次撤销、重做和刷新，拒绝重复和未知值",async({sheet,page,context,baseURL})=>{
  await page.locator('[data-col="0"]').first().click({button:"right"});
  await page.getByRole("menuitem",{name:"单选 / 多选"}).click();
  const rule=rules(page);
  await rule.getByRole("textbox", { name: "下拉选项", exact: true }).fill("001\n财务部\n采购部\n002");
  await rule.getByLabel("允许多选").check();
  await rule.getByLabel("允许空白").uncheck();
  const saved=await sheet.commit(()=>rule.getByText("应用验证").click());
  expect(saved.metadata.dataValidations[0]).toMatchObject({multiple:true,range:{startRow:0,endRow:999,startColumn:0,endColumn:0}});
  await open(page);
  const list=picker(page);
  await expect(list.getByRole("button",{name:"确定"})).toBeDisabled();
  await list.getByRole("option",{name:"001"}).click();
  const search=list.getByRole("combobox");
  await search.fill("部");
  await list.getByText("全选结果").click();
  await expect(list.getByRole("status")).toHaveText("已选 3 项");
  await search.press("ArrowDown");
  await search.press("Enter");
  await sheet.commit(()=>search.press("Control+Enter"));
  await expect(sheet.cell()).toHaveText("001, 财务部");
  await open(page);
  await list.getByText("清空").click();
  await page.keyboard.press("Escape");
  await expect(sheet.cell()).toHaveText("001, 财务部");
  await sheet.click("撤销");
  await expect(sheet.cell()).toHaveText("");
  await sheet.click("重做");
  await page.reload();
  await expect(sheet.cell()).toHaveText("001, 财务部");
  await open(page);
  await expect(list.getByRole("option",{selected:true})).toHaveText(["001","财务部"]);
  await list.getByRole("button",{name:"取消"}).click();
  await sheet.write("财务部、002",1);
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await sheet.cell(3).click();
  await page.evaluate(()=>navigator.clipboard.writeText("001, 采购部\n002"));
  const pasted=await sheet.commit(()=>page.keyboard.press("Control+V"));
  expect(pasted.cells.filter(c=>c.row>=3).map(c=>[c.column,c.value])).toEqual([[0,"001, 采购部"],[0,"002"]]);
  for(const text of ["001, 001","001, 003"]) {
    await sheet.cell(2).dblclick();
    await page.locator(".ss-grid__editor").fill(text);
    await page.keyboard.press("Enter");
    await expect(page.getByRole("alert")).toContainText("每项只能选择一次");
    expect((await sheet.read()).sheet.cells.some(c=>c.row===2)).toBe(false);
    await page.keyboard.press("Escape");
  }
});

test("仅警告可保存，重新输入后标记消失，Excel 严格回读保留多选及警告",async({sheet,page,request})=>{
  await sheet.cell().click({button:"right"});
  await page.getByRole("menuitem",{name:"数据验证",exact:true}).click();
  const rule=rules(page);
  await rule.getByRole("textbox", { name: "下拉选项", exact: true }).fill("001\n002");
  await rule.getByLabel("允许多选").check();
  await rule.getByLabel(/仅警告/).check();
  await rule.getByLabel("错误提示").fill("请复核员工编号");
  await sheet.commit(()=>rule.getByText("应用验证").click());
  await sheet.write("001, 009");
  await expect(sheet.cell()).toHaveAttribute("aria-description","请复核员工编号");
  await page.reload();
  await expect(sheet.cell()).toHaveAttribute("aria-invalid","true");
  await open(page);
  await expect(picker(page).getByRole("alert")).toContainText("1 项不在列表中");
  await picker(page).getByRole("option",{name:"002"}).click();
  await sheet.commit(()=>picker(page).getByRole("button",{name:"确定"}).click());
  await expect(sheet.cell()).toHaveText("001, 002");
  await expect(sheet.cell()).not.toHaveAttribute("aria-invalid","true");
  const api="http://127.0.0.1:8788/api/artifacts/";
  const download=await request.get(api+sheet.id+"/export/xlsx");
  expect(download.ok()).toBeTruthy();
  const result=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"多选.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:await download.body()
  }}});
  expect(result.ok(),await result.text()).toBeTruthy();
  const {id}=await result.json();
  try {
    await page.goto("/?doc="+id);
    await expect(sheet.cell()).toHaveText("001, 002");
    await open(page);
    await expect(picker(page).getByRole("option",{selected:true})).toHaveText(["001","002"]);
    await expect(picker(page)).toContainText("仅警告");
  } finally {await request.delete(api+id);}
});

test("离线草稿显式升级保留原件并跳过正在编辑的记录",async({page})=>{
  await page.goto("/upgrade-drafts.html");
  const ok=await page.evaluate(async()=>{
    const key="open-office:offline-artifact:v1:sample:";
    const record=JSON.stringify({version:1,base:{artifact:{schemaVersion:35,format:"open-office-artifact",artifactId:"sample",kind:"spreadsheet",
      payload:{kind:"spreadsheet",data:{sheets:[]}}}},pending:[{attempted:false}],redo:[]});
    localStorage.setItem(key+"one",record);
    localStorage.setItem(key+"two",record);
    await navigator.locks.request("open-office-draft:sample:one",async()=>{
      document.querySelector("button")!.click();
      while(document.querySelector("button")!.disabled) await new Promise(resolve=>setTimeout(resolve,10));
    });
    return localStorage.getItem(key+"one")===record && localStorage.getItem(key+"two")===record.replace('"schemaVersion":35','"schemaVersion":36')
      && localStorage.getItem("open-office:backup-v35:"+key+"two")===record;
  });
  expect(ok).toBeTruthy();
});
