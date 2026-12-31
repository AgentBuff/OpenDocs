import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const duplicatesMenu=(page:Page)=>page.getByRole("toolbar",{name:"数据",exact:true}).getByRole("button",{name:"重复项",exact:true});
const openDedupe=async (page:Page)=>{
  await duplicatesMenu(page).click();
  await page.getByRole("menuitem",{name:"删除重复项…",exact:true}).click();
};
const panel=(page:Page)=>page.getByRole("dialog",{name:"删除重复项"});
const apply=(page:Page)=>panel(page).getByRole("button",{name:"删除重复行"});
const data=(page:Page)=>page.getByRole("tab",{name:"数据",exact:true}).click();

test("多列判重，保留最后一条时公式、链接和加粗随记录移动，一次撤销及重做",async({page,sheet},info)=>{
  await sheet.write("工号");
  await sheet.write("金额",0,1);
  await sheet.write("ab",1);
  await sheet.write("1",1,1);
  await sheet.write("AB",2);
  await sheet.write("20",2,1);
  await sheet.click("加粗");
  await sheet.write("=B3*2",2,2);
  await sheet.cell(2,0).click();
  await page.getByRole("tab",{name:"插入",exact:true}).click();
  await page.getByRole("toolbar",{name:"插入",exact:true}).getByRole("button",{name:"链接",exact:true}).click();
  const link=page.getByRole("dialog");
  await link.getByLabel("链接地址").fill("https://example.org/item");
  await sheet.commit(()=>link.getByRole("button",{name:"插入",exact:true}).click());
  await sheet.write("选区外",2,3);
  const before=(await sheet.read()).sheet;
  await sheet.select(0,0,2,2);
  await data(page);
  await openDedupe(page);
  const preview=panel(page);
  await expect(preview).toContainText("未检测到重复数据行");
  await preview.getByText("清空选择").click();
  await expect(apply(page)).toBeDisabled();
  await preview.getByLabel(/A 列 · 工号/).check();
  await preview.getByLabel("忽略大小写").check();
  await expect(preview).toContainText("删除第 3 行，保留第 2 行");
  await preview.getByLabel("重复时").selectOption("last");
  await expect(preview).toContainText("删除第 2 行，保留第 3 行");
  await preview.screenshot({path:info.outputPath("dedupe-preview.png")});
  const after=await sheet.commit(()=>apply(page).click());
  await expect(sheet.cell(1,2)).toHaveText("40");
  await expect(sheet.cell(1,0).getByRole("link")).toHaveAttribute("href","https://example.org/item");
  await expect(sheet.cell(2,3)).toHaveText("选区外");
  expect(after.cells.find(c=>c.row===1 && c.column===2)?.formula).toBe("=B2*2");
  expect(after.cells.find(c=>c.row===1 && c.column===1)?.style?.font?.bold).toBe(true);
  await page.getByRole("tab",{name:"开始",exact:true}).click();
  expect(await sheet.click("撤销")).toEqual(before);
  expect(await sheet.click("重做")).toEqual(after);
  await page.reload();
  await expect(sheet.cell(1,2)).toHaveText("40");
});

test("远端更改时关闭旧判重结果，按名单保护工作表不能移动记录",async({browser,request,sheet,page})=>{
  await sheet.write("编号");
  await sheet.write("甲",1);
  await sheet.write("甲",2);
  const url="http://127.0.0.1:8788/api/artifacts/"+sheet.id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBe(true);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await sheet.select(0,0,2,0);
    await data(page);
    await openDedupe(page);
    await expect(apply(page)).toBeEnabled();
    await peer.locator('[data-cell="2:0"]').dblclick();
    await peer.locator(".ss-grid__editor").fill("乙");
    await peer.keyboard.press("Enter");
    await expect(panel(page)).toHaveCount(0);
    await expect(sheet.cell(2)).toHaveText("乙");
    expect((await request.patch(url+"/spreadsheet-protections",{data:{
      expectedRevision:5,expectedVersion:0,enabled:true,sheetId:"sheet-1",wholeRow:true,column:0,
      assignments:[{row:1,userId:"writer"},{row:2,userId:"writer"}],
    }})).ok()).toBeTruthy();
    await peer.reload();
    await peer.locator('[data-cell="1:0"]').click();
    await data(peer);
    await duplicatesMenu(peer).click();
    await expect(peer.getByRole("menuitem",{name:"删除重复项…",exact:true})).toBeDisabled();
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["编号","甲","乙"]);
  } finally { await peer.close(); }
});
