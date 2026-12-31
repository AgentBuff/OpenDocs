import { expect, type Page } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { test } from "./ribbon-fixture.js";

async function paste(page: Page, row: number, column: number, text: string) {
  await page.locator('[data-cell="' + row + ':' + column + '"]').click();
  await page.evaluate(value => navigator.clipboard.writeText(value), text);
  await page.keyboard.press("Control+V");
}

test("员工一次粘贴工号、长号码、金额和公式，整批检查目标行及公式，刷新后仍按原精度保存", async ({ sheet, browser, request, baseURL }) => {
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  for (const userId of ["writer","second"]) {
    expect((await request.put(url + "/collaborators/" + userId, { data: { role: "editor" } })).ok()).toBe(true);
  }
  const policy = await request.patch(url + "/spreadsheet-protections", { data: {
    sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedRevision: 1, expectedVersion: 0,
    publicHeader: true, assignments: [{ row: 1, userId: "writer" }, { row: 2, userId: "second" }],
  } });
  expect(policy.status(), await policy.text()).toBe(200);
  const peer = await browser.newPage(sheetSession("writer"));
  const cell = (column: number) => peer.locator('[data-cell="1:' + column + '"]');
  const amounts = ["000037", "123456789012345678", "13800001111", 1234, 56.5];
  const formula = "=SUM(D2:E2)";
  const calls: string[][] = [];
  peer.on("request", req => {
    if (req.method() === "POST" && req.url().endsWith("/transactions")) {
      calls.push(req.postDataJSON().commands.map((c: {typeId: string}) => c.typeId));
    }
  });
  try {
    await peer.context().grantPermissions(["clipboard-read","clipboard-write"], { origin: baseURL });
    await peer.goto("/?doc=" + sheet.id);
    await paste(peer, 1, 0, [...amounts, formula].join("\t") + "\r\n");
    await expect(cell(5)).toHaveText("1290.5");
    await expect.poll(async () => (await sheet.read()).revision).toBe(2);
    const record = (await sheet.read()).sheet.cells;
    expect(record.slice(0,5).map(c => c.value)).toEqual(amounts);
    expect(record[5].formula).toBe(formula);
    await peer.reload();
    for (const [index, value] of amounts.entries()) await expect(cell(index)).toHaveText(String(value));
    const other = await request.get(url + "/snapshot", { headers: sheetHeaders("second") });
    expect(other.ok()).toBe(true);
    expect((await other.json()).artifact.payload.data.sheets[0].cells).toEqual([]);
    await paste(peer, 1, 3, '1\t2\t=IF(FALSE,D3,1)');
    await expect(peer.getByText(/F2.*本行公式/)).toBeVisible();
    await paste(peer, 1, 0, "不能写入\n他人记录");
    await expect(peer.getByText(/目标区域包含只读或不可见/)).toBeVisible();
    // HTML, including the keyboard's values-only path, must use the same row permission checks.
    await peer.evaluate(async()=>navigator.clipboard.write([new ClipboardItem({
      "text/plain":new Blob(["10\n20"],{type:"text/plain"}),
      "text/html":new Blob(['<table><col width="174"><tr><td>10</td></tr><tr><td>20</td></tr></table>'],{type:"text/html"}),
    })]));
    await cell(0).click();
    await peer.getByRole("button",{name:"选择性粘贴",exact:true}).click();
    await expect(peer.getByRole("menuitem",{name:"仅粘贴列宽"})).toBeDisabled();
    await peer.getByRole("menuitem",{name:"仅粘贴数值"}).click();
    await expect(peer.getByText(/目标区域包含只读或不可见/)).toBeVisible();
    expect(calls).toEqual([["spreadsheet.pasteRange"]]);
    expect((await sheet.read()).sheet.cells).toEqual(record);
    await paste(peer, 1, 6, '=IF(F2>1000,"补充,说明","通过")');
    await expect(cell(6)).toHaveText("补充,说明");
    await expect.poll(async () => (await sheet.read()).revision).toBe(3);
    expect((await sheet.read()).sheet.cells).toHaveLength(7);
    // A copied H1 references D1. H2 must validate D2 after translation, not D1.
    const fromOtherBook=async(formula:string)=>{
      await cell(7).click();
      await peer.evaluate(f=>navigator.clipboard.write([new ClipboardItem({
        "text/plain":new Blob([f],{type:"text/plain"}),
        "text/html":new Blob(['<table data-ab-copy="sample" data-ab-origin="0,7"><tr><td data-ab-formula="1">1</td></tr></table>'],{type:"text/html"}),
      })]),formula);
      await peer.keyboard.press("Control+v");
    };
    await fromOtherBook("=D1");
    await expect(cell(7)).toHaveText("1234");
    await expect.poll(async () => (await sheet.read()).revision).toBe(4);
    expect((await sheet.read()).sheet.cells.find(c=>c.column===7)?.formula).toBe("=D2");
    await fromOtherBook("=D$1");
    await expect(peer.getByText(/H2.*本行公式/)).toBeVisible();
    expect((await sheet.read()).revision).toBe(4);
    await cell(3).click();
    await cell(4).click({modifiers:["Shift"]});
    await peer.evaluate(()=>navigator.clipboard.writeText("2"));
    await peer.keyboard.press("Control+Alt+v");
    const special=peer.getByRole("dialog",{name:"选择性粘贴"});
    await special.getByRole("radio",{name:"乘",exact:true}).check();
    await special.getByRole("button",{name:"确定"}).click();
    await expect.poll(async () => (await sheet.read()).revision).toBe(5);
    await expect(cell(3)).toHaveText("2468");
    await expect(cell(4)).toHaveText("113");
    await expect(cell(5)).toHaveText("2581");
    const second=await request.get(url+"/snapshot",{headers:sheetHeaders("second")});
    expect((await second.json()).artifact.payload.data.sheets[0].cells).toEqual([]);
  } finally { await peer.close(); }
});

test("单个含逗号和引号的公式整格粘贴，不覆盖右边的单元格", async ({sheet, page, context, baseURL}) => {
  await context.grantPermissions(["clipboard-read","clipboard-write"], { origin: baseURL });
  await sheet.write("保留", 0, 1);
  const formula = '=IF(SUM(1,2)=3,"达标,通过","不通过")';
  const saved = await sheet.commit(() => paste(page, 0, 0, formula));
  expect(saved.cells.map(c => c.formula ?? c.value)).toEqual([formula, "保留"]);
  await expect(sheet.cell()).toHaveText("达标,通过");
  await expect(sheet.cell(0,1)).toHaveText("保留");
});

test("单列隐私中可同时粘贴编号与公开公式，公式落进隐私列时整批拒绝", async ({ sheet, browser, request, baseURL }) => {
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  const policy = await request.patch(url + "/spreadsheet-protections", { data: {
    sheetId: "sheet-1", column: 2, enabled: true, expectedRevision: 1, expectedVersion: 0,
  } });
  expect(policy.status(), await policy.text()).toBe(200);
  for (const userId of ["writer","second"]) {
    expect((await request.put(url + "/collaborators/" + userId, { data: { role: "editor" } })).ok()).toBe(true);
  }
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.context().grantPermissions(["clipboard-read","clipboard-write"], { origin: baseURL });
    await peer.goto("/?doc=" + sheet.id);
    await paste(peer,1,1,"21\t=B2*2\t42");
    await expect(peer.getByText(/C2.*隐私列.*不能粘贴公式/)).toBeVisible();
    expect((await sheet.read()).revision).toBe(1);
    const secret = "000000000000000045";
    await paste(peer,1,1,"21\t" + secret + "\t=B2*2");
    await expect(peer.locator('[data-cell="1:3"]')).toHaveText("42");
    await expect.poll(async () => (await sheet.read()).revision).toBe(2);
    expect((await sheet.read()).sheet.cells.map(c=>c.formula ?? c.value)).toEqual([21,secret,"=B2*2"]);
    const visible = await request.get(url + "/snapshot", {headers:sheetHeaders("second")});
    expect(visible.status()).toBe(200);
    expect((await visible.json()).artifact.payload.data.sheets[0].cells).toMatchObject([
      {row:1,column:1,value:21},{row:1,column:3,formula:"=B2*2"},
    ]);
    await peer.reload();
    await expect(peer.locator('[data-cell="1:2"]')).toHaveText(secret);
    await peer.locator('[data-cell="1:1"]').click();
    await peer.locator('[data-cell="1:2"]').click({modifiers:["Shift"]});
    await peer.evaluate(()=>navigator.clipboard.writeText("2"));
    await peer.keyboard.press("Control+Alt+v");
    const special=peer.getByRole("dialog",{name:"选择性粘贴"});
    await special.getByRole("radio",{name:"加",exact:true}).check();
    await special.getByRole("button",{name:"确定"}).click();
    await expect(peer.getByText(/隐私列不支持粘贴运算/)).toBeVisible();
    expect((await sheet.read()).revision).toBe(2);
  } finally { await peer.close(); }
});

test("名单成员转置外部多行到本人行，保留编号，超出权限不写入任意一格", async ({ sheet, browser, request, baseURL }) => {
  const url = "http://127.0.0.1:8788/api/artifacts/" + sheet.id;
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBe(true);
  const policy = await request.patch(url + "/spreadsheet-protections", { data: {
    sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedRevision: 1, expectedVersion: 0,
    publicHeader: true, assignments: [{ row: 1, userId: "writer" }],
  } });
  expect(policy.status(), await policy.text()).toBe(200);
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.context().grantPermissions(["clipboard-read","clipboard-write"], { origin: baseURL });
    await peer.goto("/?doc=" + sheet.id);
    const transpose = async (text: string) => {
      await peer.locator('[data-cell="1:0"]').click({button:"right"});
      await peer.evaluate(value => navigator.clipboard.writeText(value),text);
      await peer.getByRole("menuitem", {name:"转置粘贴",exact:true}).click();
    };
    await transpose("拒绝部分写入\t他人行");
    await expect(peer.getByText(/目标区域包含只读或不可见/)).toBeVisible();
    expect((await sheet.read()).revision).toBe(1);
    await transpose("00037\n123456789012345678\n56.5");
    await expect.poll(async () => (await sheet.read()).revision).toBe(2);
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["00037","123456789012345678",56.5]);
    await peer.reload();
    await expect(peer.locator('[data-cell="1:1"]')).toHaveText("123456789012345678");
  } finally { await peer.close(); }
});

test("整行隐私按转置前地址检查相对公式，链接仅限当前行",async({sheet,request,browser,baseURL})=>{
  const url="http://127.0.0.1:8788/api/artifacts/"+sheet.id;
  for (const u of ["writer","second"])
    expect((await request.put(url+"/collaborators/"+u,{data:{role:"editor"}})).ok()).toBeTruthy();
  const result=await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId:"sheet-1",column:0,wholeRow:true,enabled:true,expectedRevision:1,expectedVersion:0,
    publicHeader:true,assignments:[{row:1,userId:"writer"},{row:2,userId:"second"},{row:3,userId:"writer"}],
  }});
  expect(result.ok(),await result.text()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  const cell=(r:number,c:number)=>peer.locator('[data-cell="'+r+':'+c+'"]');
  try {
    await peer.context().grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
    await peer.goto("/?doc="+sheet.id);
    await paste(peer,1,3,"25\t16");
    await expect.poll(async()=>(await sheet.read()).revision).toBe(2);
    const transpose=async(formula:string)=>{
      await cell(1,7).click();
      await peer.evaluate(f=>navigator.clipboard.write([new ClipboardItem({
        "text/plain":new Blob(["5\n"+f],{type:"text/plain"}),
        "text/html":new Blob(['<table data-ab-copy="sample" data-ab-origin="0,7"><tr><td>5</td></tr><tr><td data-ab-formula="1">16</td></tr></table>'],{type:"text/html"}),
      })]),formula);
      await peer.keyboard.press("Control+Alt+v");
      const dialog=peer.getByRole("dialog",{name:"选择性粘贴"});
      await dialog.getByLabel("转置行列").check();
      await dialog.getByRole("button",{name:"确定"}).click();
    };
    await transpose("=D1");
    await expect(peer.getByText(/I2.*本行公式/)).toBeVisible();
    expect((await sheet.read()).revision).toBe(2);
    await transpose("=D2");
    await expect(cell(1,8)).toHaveText("16");
    await expect.poll(async()=>(await sheet.read()).revision).toBe(3);
    expect((await sheet.read()).sheet.cells.find(c=>c.column===8)?.formula).toBe("=E2");
    await cell(1,3).click();
    await peer.keyboard.press("Control+c");
    await expect.poll(()=>peer.evaluate(()=>navigator.clipboard.readText())).toBe("25");
    const link=async(r:number)=>{
      await cell(r,5).click();
      await peer.getByRole("button",{name:"选择性粘贴",exact:true}).click();
      await peer.getByRole("menuitem",{name:"粘贴链接",exact:true}).click();
    };
    await link(3);
    await expect(peer.getByText(/整行隐私只支持链接到本行/)).toBeVisible();
    expect((await sheet.read()).revision).toBe(3);
    await link(1);
    await expect(cell(1,5)).toHaveText("25");
    await expect.poll(async()=>(await sheet.read()).revision).toBe(4);
    const other=await request.get(url+"/snapshot",{headers:sheetHeaders("second")});
    expect((await other.json()).artifact.payload.data.sheets[0].cells).toEqual([]);
  } finally { await peer.close(); }
});
